$word = New-Object -ComObject Word.Application
$word.Visible = $false
$doc = $word.Documents.Add()
$sel = $word.Selection

function AddHeading($text, $level) {
    $sel.Style = $doc.Styles("Heading $level")
    $sel.TypeText($text)
    $sel.TypeParagraph()
}

function AddPara($text) {
    $sel.Style = $doc.Styles("Normal")
    $sel.TypeText($text)
    $sel.TypeParagraph()
}

function AddBullet($text) {
    $sel.Style = $doc.Styles("List Bullet")
    $sel.TypeText($text)
    $sel.TypeParagraph()
}

function AddNote($text) {
    $sel.Style = $doc.Styles("Normal")
    $sel.Font.Italic = $true
    $sel.Font.Color = 0x595959
    $sel.TypeText($text)
    $sel.Font.Italic = $false
    $sel.Font.Color = 0
    $sel.TypeParagraph()
}

function AddTable($headers, $rows) {
    $sel.Style = $doc.Styles("Normal")
    $cols = $headers.Count
    $totalRows = $rows.Count + 1
    $tbl = $doc.Tables.Add($sel.Range, $totalRows, $cols)
    $tbl.Style = "Table Grid"
    for ($c = 0; $c -lt $cols; $c++) {
        $cell = $tbl.Cell(1, $c+1)
        $cell.Range.Text = $headers[$c]
        $cell.Range.Bold = $true
        $cell.Shading.BackgroundPatternColor = 4747520
        $cell.Range.Font.Color = 16777215
    }
    for ($r = 0; $r -lt $rows.Count; $r++) {
        for ($c = 0; $c -lt $cols; $c++) {
            $tbl.Cell($r+2, $c+1).Range.Text = $rows[$r][$c]
        }
    }
    $rng = $tbl.Range
    $rng.Collapse(0)
    $sel.SetRange($rng.End, $rng.End)
    $sel.TypeParagraph()
}

# ===== TITLE =====
$sel.Style = $doc.Styles("Title")
$sel.TypeText("Active Directory GPO Security Recommendations")
$sel.TypeParagraph()
$sel.Style = $doc.Styles("Subtitle")
$sel.TypeText("Windows Server 2022 - Comprehensive Hardening Guide")
$sel.TypeParagraph()
$sel.TypeParagraph()
AddPara 'This document provides a complete set of Group Policy Object (GPO) recommendations for securing an Active Directory environment running on Windows Server 2022. All policies should be tested in a staging environment before production deployment.'

# ===== 1. PASSWORD =====
AddHeading "1. Password and Account Lockout Policy" 1
AddPara "Apply to: Default Domain Policy"
AddHeading "Password Settings" 2
AddTable @("Setting","Recommended Value","Reason") @(
    @("Minimum Password Length","14 characters","Resists brute-force and password-spraying attacks"),
    @("Password Complexity","Enabled","Requires mixed character types"),
    @("Password History","24 passwords","Prevents cycling between old passwords"),
    @("Maximum Password Age","60 days","Limits exposure window if credential is compromised"),
    @("Minimum Password Age","1 day","Prevents immediate re-use to bypass history")
)
AddHeading "Account Lockout Settings" 2
AddTable @("Setting","Recommended Value","Reason") @(
    @("Account Lockout Threshold","5 attempts","Stops password-guessing attacks"),
    @("Lockout Duration","30 minutes","Slows attackers without excessive help-desk load"),
    @("Reset Lockout Counter After","15 minutes","Balances usability and security")
)
AddNote "Note: Use Fine-Grained Password Policies (PSOs) for service accounts and admin accounts - see Section 14."

# ===== 2. LAPS =====
AddHeading "2. Windows LAPS (Local Administrator Password Solution)" 1
AddPara "Problem: Many environments use the same local administrator password across all machines. If one machine is compromised, attackers can move laterally using the same credential."
AddPara "Solution: Windows LAPS (built into Windows Server 2022 and Windows 11 22H2+) generates unique, auto-rotating passwords per machine stored securely in Active Directory."
AddHeading "Recommended Settings" 2
AddTable @("Setting","Recommended Value") @(
    @("Password Length","15-20 characters"),
    @("Password Rotation","Every 30 days"),
    @("Backup Location","Active Directory (or Azure AD for hybrid environments)"),
    @("Post-Auth Action","Reset password after each use"),
    @("Admin Account Name","Custom name - do not use the default Administrator account name")
)
AddHeading "Benefits" 2
AddBullet "Stops lateral movement across machines"
AddBullet "Reduces ransomware spread"
AddBullet "Simplifies local admin credential management"
AddBullet "Full audit trail of who retrieved which password and when"

# ===== 3. DEFENDER AV =====
AddHeading "3. Microsoft Defender Antivirus" 1
AddHeading "Enable the Following" 2
AddBullet "Real-time protection"
AddBullet "Cloud-delivered protection (set to High)"
AddBullet "Network protection (Block mode)"
AddBullet "Script scanning"
AddBullet "Behavior monitoring"
AddBullet "Tamper protection - prevent users or malware disabling Defender"
AddHeading "Configuration Path" 2
AddBullet 'Computer Configuration > Administrative Templates > Windows Components > Microsoft Defender Antivirus'
AddPara "Do not allow users to disable protection. Tamper Protection should also be enforced via Microsoft Intune or Defender for Endpoint policy."
AddNote "Windows Defender on Windows Server 2022 is significantly stronger than many organisations realise and integrates natively with Microsoft Sentinel and Defender XDR."

# ===== 4. ASR =====
AddHeading "4. Defender Attack Surface Reduction (ASR) Rules" 1
AddPara "Problem: Most ransomware and malware enters through Office documents, email attachments, PowerShell, and script execution. ASR rules block these techniques at the kernel level."
AddHeading "Enable These ASR Rules" 2
AddTable @("Rule","Protection") @(
    @("Block Office apps creating child processes","Prevents Word/Excel spawning cmd.exe or PowerShell"),
    @("Block credential theft from LSASS","Protects LSASS from credential-dumping tools like Mimikatz"),
    @("Block executables from email and webmail","Stops malware launched from email downloads"),
    @("Block Office apps injecting into other processes","Prevents code injection from Office macros"),
    @("Block JavaScript/VBScript launching executables","Stops script-based dropper malware"),
    @("Block untrusted/unsigned processes from USB","Reduces USB-borne malware risk"),
    @("Block persistence via WMI event subscription","Stops a common attacker persistence technique"),
    @("Block abuse of exploited vulnerable signed drivers","Blocks BYOVD (Bring Your Own Vulnerable Driver) attacks")
)
AddHeading "Deployment Approach" 2
AddBullet "Step 1: Set all rules to Audit mode for 30 days"
AddBullet "Step 2: Review logs in Event Viewer or Microsoft Defender portal"
AddBullet "Step 3: Create exclusions for legitimate false positives"
AddBullet "Step 4: Switch to Block (Enforce) mode"

# ===== 5. PS LOGGING =====
AddHeading "5. PowerShell Logging" 1
AddPara "Why: Modern attacks heavily use PowerShell. Without logging, you cannot determine what scripts were executed during an incident. All three logging types should be enabled together."
AddTable @("Log Type","What It Records","GPO Path") @(
    @("Script Block Logging","Full content of every PowerShell script executed","Administrative Templates > Windows Components > Windows PowerShell"),
    @("Module Logging","All commands passed to PowerShell modules","Administrative Templates > Windows Components > Windows PowerShell"),
    @("Transcription Logging","Full text transcript of every PS session","Administrative Templates > Windows Components > Windows PowerShell")
)
AddBullet "Set transcription log path to a write-only network share accessible only by the security team"
AddBullet "Enable Invoke-Expression logging to capture obfuscated commands"
AddNote "Combined with audit policies, full PowerShell logging enables rapid incident response and forensic reconstruction of attacker activity."

# ===== 6. AUDIT POLICIES =====
AddHeading "6. Advanced Audit Policies" 1
AddBullet 'Path: Computer Configuration > Windows Settings > Security Settings > Advanced Audit Policy Configuration'
AddTable @("Category","Events to Audit","Why") @(
    @("Logon/Logoff","Success and Failure","Tracks user logins and failed attempts"),
    @("Account Management","Success and Failure","Tracks user creation, password resets, group changes"),
    @("Directory Service","Success and Failure","Tracks all AD object modifications"),
    @("Process Creation","Success","Records cmd.exe, powershell.exe, rundll32.exe - enable command-line auditing"),
    @("Object Access","Failure","Tracks access attempts to sensitive files and folders"),
    @("Policy Change","Success and Failure","Detects GPO and audit policy tampering"),
    @("Privilege Use","Failure","Detects privilege escalation attempts"),
    @("System Events","Success and Failure","Tracks system start/stop and audit log clearing"),
    @("Kerberos Authentication","Success and Failure","Detects Kerberoasting and ticket abuse"),
    @("Special Logon","Success","Detects admin-level logons")
)
AddHeading "Enable Command-Line Process Auditing" 2
AddBullet 'Computer Configuration > Administrative Templates > System > Audit Process Creation'
AddBullet "Enable: Include command line in process creation events"
AddNote "Benefit: Supports threat detection, forensic investigation, and compliance requirements."

# ===== 7. SMB =====
AddHeading "7. SMB Security" 1
AddHeading "Disable SMBv1" 2
AddPara "SMBv1 is an obsolete, vulnerable protocol exploited in WannaCry and NotPetya ransomware attacks. It must be disabled on all systems without exception."
AddBullet 'GPO: Computer Configuration > Administrative Templates > Network > Lanman Workstation'
AddBullet "Enable insecure guest logons = Disabled"
AddBullet "Also enforce via PowerShell: Set-SmbServerConfiguration -EnableSMB1Protocol False"
AddHeading "Enable SMB Signing" 2
AddTable @("Setting","Value") @(
    @("Microsoft network client: Digitally sign communications (always)","Enabled"),
    @("Microsoft network server: Digitally sign communications (always)","Enabled"),
    @("Microsoft network client: Digitally sign communications (if server agrees)","Enabled"),
    @("Microsoft network server: Digitally sign communications (if client agrees)","Enabled")
)
AddHeading "Enable SMB Encryption (Server 2022 Feature)" 2
AddBullet "Server 2022 supports SMB 3.1.1 with AES-256 encryption - enable for all sensitive file shares"
AddBullet "Enforce via: Set-SmbServerConfiguration -EncryptData True"

# ===== 8. NTLM =====
AddHeading "8. NTLM Hardening" 1
AddPara "Problem: NTLM is older and weaker than Kerberos. NTLMv1 is trivially crackable. NTLM relay attacks are a major Active Directory attack vector used in most real-world breaches."
AddTable @("Setting","Recommended Value","Path") @(
    @("LAN Manager Authentication Level","Send NTLMv2 only - refuse LM and NTLMv1","Security Settings > Local Policies > Security Options"),
    @("Minimum session security (clients)","Require NTLMv2 and 128-bit encryption","Security Settings > Local Policies > Security Options"),
    @("Minimum session security (servers)","Require NTLMv2 and 128-bit encryption","Security Settings > Local Policies > Security Options"),
    @("Restrict NTLM: Outgoing NTLM traffic","Audit All then Deny All","Security Settings > Local Policies > Security Options"),
    @("Restrict NTLM: Incoming NTLM traffic to DC","Deny All Domain Accounts","Security Settings > Local Policies > Security Options")
)
AddBullet "Step 1: Set all NTLM restrictions to Audit mode and review for 30 days"
AddBullet "Step 2: Identify and migrate legacy applications relying on NTLM"
AddBullet "Step 3: Enforce NTLMv2 only and move all systems to Kerberos where possible"
AddNote "Benefit: Reduces credential relay attacks including Pass-the-Hash and NTLM relay."

# ===== 9. KERBEROS =====
AddHeading "9. Kerberos Hardening" 1
AddPara "Kerberos is the preferred AD authentication protocol, but default settings allow weak RC4 encryption exploited in Kerberoasting and AS-REP Roasting attacks."
AddHeading "Enforce AES Encryption Only" 2
AddTable @("Setting","Value","Path") @(
    @("Network security: Configure encryption types for Kerberos","AES128 and AES256 only - uncheck RC4_HMAC_MD5","Security Settings > Local Policies > Security Options"),
    @("Kerberos armoring (FAST)","Enabled","Account Policies > Kerberos Policy"),
    @("Maximum ticket lifetime","10 hours","Account Policies > Kerberos Policy"),
    @("Maximum service ticket lifetime","600 minutes","Account Policies > Kerberos Policy"),
    @("Enforce user logon restrictions","Enabled","Account Policies > Kerberos Policy")
)
AddNote "Warning: Before disabling RC4, audit all service account SPNs to ensure they are configured for AES. Run: Get-ADUser -Filter {ServicePrincipalName -ne [string]::Empty} -Properties ServicePrincipalName"

# ===== 10. CREDENTIAL GUARD =====
AddHeading "10. Credential Guard and Virtualization-Based Security (VBS)" 1
AddPara "Windows Server 2022 supports VBS natively. Credential Guard isolates NTLM hashes and Kerberos tickets in a hardware-protected memory enclave, preventing tools like Mimikatz from extracting credentials even with admin access."
AddHeading "Enable via GPO" 2
AddBullet 'Path: Computer Configuration > Administrative Templates > System > Device Guard'
AddBullet "Turn on Virtualization Based Security: Enabled"
AddBullet "Select Platform Security Level: Secure Boot and DMA Protection"
AddBullet "Credential Guard Configuration: Enabled with UEFI lock"
AddBullet "Secure Launch Configuration: Enabled"
AddNote "UEFI lock prevents attackers from disabling Credential Guard even with administrator rights. Requires compatible hardware (most modern servers support this via BIOS settings)."

# ===== 11. WDIGEST =====
AddHeading "11. WDigest Authentication - Must Be Disabled" 1
AddPara "WDigest is a legacy protocol that stores plaintext passwords in memory. Even on Server 2022, attackers can re-enable it via a simple registry modification. GPO must enforce it stays disabled permanently."
AddHeading "GPO Registry Preference Setting" 2
AddBullet 'Path: Computer Configuration > Preferences > Windows Settings > Registry'
AddBullet 'Key: HKLM\SYSTEM\CurrentControlSet\Control\SecurityProviders\WDigest'
AddBullet 'Value name: UseLogonCredential | Type: DWORD | Value: 0'
AddBullet "Apply action: Replace (enforces the value even if changed locally)"
AddNote "This setting is actively targeted by attackers who gain initial access. Enforcing via GPO ensures it cannot be re-enabled by local admins or malware."

# ===== 12. LDAP =====
AddHeading "12. LDAP Security - Signing and Channel Binding" 1
AddTable @("Setting","Value","Path") @(
    @("LDAP server signing requirements","Require signing","DC Security Policy > Security Options"),
    @("LDAP client signing requirements","Require signing","Security Settings > Security Options"),
    @("LDAP server channel binding token requirements","Always","DC Security Policy > Security Options")
)
AddPara "Both settings must be enabled together. LDAP signing alone can be bypassed via relay attacks - channel binding (required since Microsoft advisory KB4520412) closes this gap."
AddNote "Without channel binding, even signed LDAP sessions can be relayed by attackers to escalate privileges or dump the AD database."

# ===== 13. RDP =====
AddHeading "13. RDP Security" 1
AddPara "RDP is one of the top entry points for ransomware and targeted attacks. These settings significantly reduce the attack surface."
AddTable @("Setting","Recommended Value") @(
    @("Network Level Authentication (NLA)","Required"),
    @("Security Layer","SSL/TLS - not RDP native security"),
    @("Encryption Level","High"),
    @("Audit RDP logons","Success and Failure"),
    @("Session timeout (idle)","15 minutes"),
    @("Session timeout (disconnected)","30 minutes"),
    @("Restrict RDP access","GG-RDP-Users group only - deny all others by default"),
    @("Disable RDP where not needed","Enforce via GPO"),
    @("RestrictedAdmin mode","Enabled - prevents credential caching during admin RDP sessions")
)
AddHeading "RestrictedAdmin Mode" 2
AddPara "Prevents administrator credentials from being stored on the remote machine during an RDP session. If the remote machine is compromised, the admin credentials are not at risk."
AddBullet 'Registry: HKLM\System\CurrentControlSet\Control\Lsa'
AddBullet "Value: DisableRestrictedAdmin = 0 (DWORD) - this ENABLES RestrictedAdmin"
AddBullet "Use mstsc /restrictedadmin when connecting, or configure via Defender for Endpoint"

# ===== 14. PROTECTED USERS =====
AddHeading "14. Protected Users Security Group" 1
AddPara "The Protected Users group is a free, high-impact AD security feature available from Server 2012 R2 onwards. Members cannot use legacy authentication protocols regardless of other settings."
AddHeading "Members Cannot Use" 2
AddBullet "NTLM authentication (forced to Kerberos only)"
AddBullet "RC4 Kerberos encryption (forced to AES)"
AddBullet "Credential delegation (no CredSSP or unconstrained Kerberos delegation)"
AddBullet "Cached credentials (cannot log on offline if DC is unreachable)"
AddHeading "Who Should Be Members" 2
AddBullet "All Domain Admins"
AddBullet "All Enterprise Admins"
AddBullet "All Schema Admins"
AddBullet "All Tier-0 privileged accounts"
AddNote "Warning: Test thoroughly before adding accounts. Service accounts relying on NTLM or delegation will break. Do not add accounts without verifying compatibility first."

# ===== 15. FINE-GRAINED PASSWORDS =====
AddHeading "15. Fine-Grained Password Policies (PSOs)" 1
AddPara "The Default Domain Policy supports only one password policy for all users. Fine-Grained Password Policies (PSOs) allow different policies per group - essential for a tiered security model."
AddTable @("Account Tier","Min Length","Lockout Threshold","Max Age","History") @(
    @("Regular Users","14 characters","5 attempts","60 days","24 passwords"),
    @("Service Accounts","20 characters","3 attempts","Never - use gMSA instead","24 passwords"),
    @("Admin Accounts (Tier 0 and 1)","20 characters","3 attempts","60 days","24 passwords"),
    @("Break-glass Emergency Accounts","25+ characters","No lockout","180 days","24 passwords")
)
AddNote "Implement PSOs via: Active Directory Administrative Center > System > Password Settings Container. PSOs take precedence over Default Domain Policy for targeted security groups."

# ===== 16. PRINT SPOOLER =====
AddHeading "16. Print Spooler and PrintNightmare Mitigation" 1
AddPara "PrintNightmare (CVE-2021-34527) allowed attackers to achieve SYSTEM-level code execution via the Print Spooler service - particularly devastating on Domain Controllers."
AddHeading "Domain Controllers - Disable Print Spooler" 2
AddBullet 'Computer Configuration > Windows Settings > Security Settings > System Services'
AddBullet "Print Spooler: Startup type = Disabled"
AddBullet "Apply only to Domain Controllers OU"
AddHeading "Workstations and Member Servers" 2
AddTable @("Setting","Value") @(
    @("Point and Print Restrictions","Enabled - users cannot install drivers without admin approval"),
    @("Elevate privileges when installing drivers","Disabled"),
    @("Security prompt when connecting to print servers","Show warning and elevation prompt"),
    @("Package Point and Print - approved servers only","Enabled - list only approved print servers")
)

# ===== 17. FIREWALL =====
AddHeading "17. Windows Firewall GPO" 1
AddPara "Without a GPO-managed firewall policy, individual machines can have their firewall disabled or misconfigured by local admins. GPO enforces a consistent baseline that cannot be overridden."
AddTable @("Profile","Setting","Value") @(
    @("All Profiles","Firewall State","On - enforced"),
    @("All Profiles","Inbound Connections","Block by default"),
    @("All Profiles","Outbound Connections","Allow by default"),
    @("Domain Profile","Allow Remote Management","From management IP range only"),
    @("Domain Profile","Allow RDP","From jump host IP addresses only"),
    @("Domain Profile","Allow ICMP (ping)","From within domain subnet only"),
    @("Public Profile","Block all inbound","No exceptions")
)
AddBullet "Create a dedicated GPO named GPO-Firewall-Baseline"
AddBullet "Layer additional rules per server role: Domain Controller, file server, web server"
AddBullet 'Path: Computer Configuration > Windows Settings > Security Settings > Windows Defender Firewall with Advanced Security'

# ===== 18. EVENT LOG SIZING =====
AddHeading "18. Event Log Sizing" 1
AddPara "Audit policies are useless if logs are overwritten before investigation. The default Security log size (20MB) fills rapidly in a busy AD environment, destroying forensic evidence."
AddTable @("Log","Recommended Size","Retention") @(
    @("Security Log","1 GB minimum on workstations - 4 GB on DCs","Overwrite as needed"),
    @("System Log","256 MB","Overwrite as needed"),
    @("Application Log","256 MB","Overwrite as needed"),
    @("PowerShell Operational Log","1 GB","Overwrite as needed"),
    @("Sysmon Log (if deployed)","2 GB","Overwrite as needed")
)
AddBullet 'Path: Computer Configuration > Administrative Templates > Windows Components > Event Log Service'
AddNote "Forward logs to a SIEM (Microsoft Sentinel, Splunk, etc.) via Windows Event Forwarding (WEF) for long-term retention and centralised detection."

# ===== 19. LOCAL ADMIN =====
AddHeading "19. Local Administrator Group Management" 1
AddPara "Problem: Users frequently receive unnecessary local administrator rights, enabling malware installation and security tool disablement."
AddHeading "Restricted Groups GPO" 2
AddBullet "Restrict local Administrators group to: LAPS-managed local admin + GG-Workstation-Admins only"
AddBullet "Remove all domain user accounts from local Administrators"
AddBullet 'Path: Computer Configuration > Windows Settings > Security Settings > Restricted Groups'
AddBullet "Or use the newer method via Local Users and Groups under Preferences"
AddHeading "Group Managed Service Accounts (gMSA)" 2
AddBullet "Use gMSA for all Windows service accounts instead of regular user accounts"
AddBullet "gMSA passwords are auto-rotated by AD every 30 days - no human knows the password"
AddBullet "Eliminates shared service account credential risk"
AddBullet "Create with: New-ADServiceAccount -Name svc-appname -ManagedPasswordIntervalInDays 30"

# ===== 20. WDAC =====
AddHeading "20. Windows Defender Application Control (WDAC)" 1
AddPara "WDAC provides kernel-level application whitelisting. It is stronger than AppLocker - enforced before user-mode code runs. Significantly reduces ransomware and living-off-the-land (LotL) attacks."
AddHeading "Phased Deployment" 2
AddTable @("Phase","Action","Duration") @(
    @("1. Audit","Deploy base policy in Audit mode - logs what would be blocked without blocking it","30-60 days"),
    @("2. Review","Analyse audit logs, identify legitimate apps, create allow rules for them","2 weeks"),
    @("3. Enforce","Switch to Enforce mode - blocks unapproved executables","Ongoing"),
    @("4. Managed Installer","Tag SCCM/Intune as Managed Installer - apps it deploys are automatically trusted","Alongside Step 3")
)
AddHeading "Priority Targets for WDAC" 2
AddBullet "All Domain Controllers: strict policy allowing only DC-related binaries"
AddBullet "Privileged Access Workstations (PAWs): very strict policy, few approved apps"
AddBullet "Standard workstations: Managed Installer plus base Microsoft allowlist policy"

# ===== 21. BITLOCKER =====
AddHeading "21. BitLocker Encryption" 1
AddPara "Full disk encryption protects AD credentials and sensitive data if a device is physically stolen or a drive is removed from its chassis."
AddTable @("Device Type","Setting","Notes") @(
    @("Workstations","BitLocker with TPM + PIN","Protects against physical theft"),
    @("Laptops","BitLocker with TPM + PIN (mandatory)","Highest priority - most likely device to be lost or stolen"),
    @("Member Servers","BitLocker with TPM","Protects data at rest in the data centre"),
    @("Domain Controllers","BitLocker with TPM + PIN","Critical - DCs hold all AD secrets")
)
AddBullet 'Store recovery keys in Active Directory: Computer Configuration > BitLocker Drive Encryption'
AddBullet "Require recovery key backup before encryption is enabled"
AddBullet "Use XTS-AES 256-bit encryption mode for all new volumes"

# ===== 22. USB =====
AddHeading "22. USB and Removable Media Control" 1
AddPara "USB drives are a common malware entry point and data exfiltration method, frequently used in targeted and insider threat scenarios."
AddTable @("Setting","Value","Path") @(
    @("Removable Disks: Deny Write Access","Enabled","Administrative Templates > System > Removable Storage Access"),
    @("Removable Disks: Deny Execute Access","Enabled","Administrative Templates > System > Removable Storage Access"),
    @("CD and DVD: Deny Write Access","Enabled","Administrative Templates > System > Removable Storage Access"),
    @("Turn off Autoplay","Enabled - All Drives","Administrative Templates > Windows Components > AutoPlay Policies"),
    @("Default AutoRun Behavior","Do not execute any autorun commands","Administrative Templates > Windows Components > AutoPlay Policies")
)
AddNote "For environments where staff require legitimate USB access (IT technicians etc.), use Defender for Endpoint device control to allow only specific approved device IDs."

# ===== 23. OFFICE =====
AddHeading "23. Microsoft Office Hardening" 1
AddTable @("Setting","Value","Protection") @(
    @("Macros from Internet","Blocked","Stops the most common malware delivery mechanism"),
    @("Protected View - Internet files","Enabled","Opens internet-sourced files in sandbox"),
    @("Protected View - Email attachments","Enabled","Opens email attachments in sandbox"),
    @("Protected View - Unsafe locations","Enabled","Opens files from risky paths in sandbox"),
    @("Legacy ActiveX controls","Disabled","Removes old code execution attack vector"),
    @("Automatic content execution","Disabled","Prevents auto-run of embedded objects"),
    @("DDE (Dynamic Data Exchange)","Disabled","Blocks DDE-based malware technique"),
    @("OLE package activation","Disabled","Prevents embedded object execution")
)
AddNote "Since February 2022 Microsoft blocks macros from internet-sourced Office files by default. GPO ensures this cannot be overridden by users or reverted by malware."

# ===== 24. BROWSER =====
AddHeading "24. Browser Hardening" 1
AddHeading "Microsoft Edge" 2
AddTable @("Setting","Value") @(
    @("SmartScreen","Enabled"),
    @("Password manager","Disabled - enforce enterprise password manager instead"),
    @("Unsafe downloads","Blocked"),
    @("Automatic updates","Enabled"),
    @("Extension install sources","Restricted to approved sources only"),
    @("Safe Browsing","Enhanced mode"),
    @("Certificate errors","Users cannot bypass certificate warnings"),
    @("Flash and legacy plugins","Disabled")
)
AddNote "Apply equivalent settings for Google Chrome via Chrome ADMX templates available from Google. Do not allow browser-based password storage - enforce an approved enterprise password manager."

# ===== 25. DC GPO =====
AddHeading "25. Domain Controller Security GPO" 1
AddPara "Apply ONLY to the Domain Controllers OU. DCs are the most critical systems in any AD environment and require hardening beyond standard member server settings."
AddHeading "Authentication and Protocol Settings" 2
AddBullet "Enable LDAP signing: Require signing"
AddBullet "Enable LDAP channel binding: Always"
AddBullet "Enable SMB signing: Required on both server and client"
AddBullet "Enable Microsoft Defender with all features and Advanced auditing"
AddBullet "Enable Kerberos auditing: Success and Failure"
AddBullet "Disable RC4 Kerberos encryption (AES only)"
AddBullet "Enable Credential Guard and VBS"
AddHeading "Access Restrictions on Domain Controllers" 2
AddBullet "Restrict local logon to: Domain Admins and Enterprise Admins only"
AddBullet "Deny RDP access to all users - use Privileged Access Workstations for DC administration"
AddBullet "Disable browser use on DCs - no general internet access"
AddBullet "Disable Print Spooler service"
AddBullet "Disable unnecessary services: Fax, Bluetooth, Remote Registry, IIS if not required"
AddHeading "DC-Specific Audit Events" 2
AddBullet "Directory Service Access: Success and Failure"
AddBullet "Directory Service Changes: Success and Failure"
AddBullet "Directory Service Replication: Failure"
AddBullet "Kerberos Authentication Service: Success and Failure"
AddBullet "Kerberos Service Ticket Operations: Success and Failure"

# ===== 26. GPO STRUCTURE =====
AddHeading "26. Recommended GPO Structure" 1
AddTable @("GPO Name","Applied To","Purpose") @(
    @("GPO-Password-Policy","Domain root","Password and lockout settings"),
    @("GPO-Security-Baseline-Workstations","Workstations OU","Core workstation hardening"),
    @("GPO-Security-Baseline-Servers","Servers OU","Core server hardening"),
    @("GPO-DC-Hardening","Domain Controllers OU","DC-specific security settings"),
    @("GPO-Defender-ASR","All computers","ASR rules and Defender settings"),
    @("GPO-Audit-Policy","All computers","Advanced audit policies and log sizes"),
    @("GPO-PowerShell-Logging","All computers","Script block, module, and transcript logging"),
    @("GPO-LAPS","Workstations OU","Windows LAPS configuration"),
    @("GPO-Firewall-Baseline","All computers","Windows Firewall enforcement"),
    @("GPO-BitLocker","Workstations OU","BitLocker encryption"),
    @("GPO-USB-Control","All computers","Removable media restrictions"),
    @("GPO-Office-Hardening","All computers","Office macro and security settings"),
    @("GPO-Browser-Hardening","All computers","Edge and Chrome security settings"),
    @("GPO-Credential-Guard","Workstations and Servers OU","VBS and Credential Guard")
)
AddHeading "GPO Management Best Practices" 2
AddBullet "Test all GPOs in a staging OU before production deployment"
AddBullet "Add GPO comments documenting the purpose and date of each setting"
AddBullet "Link GPOs at the lowest applicable OU - avoid linking at domain root where possible"
AddBullet "Use WMI filters or security filtering to target specific device types"
AddBullet "Review and validate GPO settings quarterly and after any major Microsoft security updates"

# ===== SUMMARY TABLE =====
AddHeading "Summary: Priority Implementation Order" 1
AddTable @("Priority","GPO or Setting","Risk Addressed") @(
    @("Critical","Disable SMBv1","WannaCry and NotPetya-style ransomware"),
    @("Critical","WDigest disabled via GPO preference","Plaintext password extraction from memory"),
    @("Critical","Credential Guard and VBS","LSASS credential dumping via Mimikatz and similar"),
    @("Critical","LDAP signing and channel binding","LDAP relay and privilege escalation attacks"),
    @("Critical","Disable Print Spooler on DCs","PrintNightmare and related print driver exploits"),
    @("Critical","LAPS deployment","Lateral movement using shared local admin credentials"),
    @("High","ASR rules - Audit then Enforce","Office and email-based malware delivery"),
    @("High","Kerberos AES-only - disable RC4","Kerberoasting and AS-REP Roasting attacks"),
    @("High","Protected Users group for all admins","Credential theft from privileged accounts"),
    @("High","Windows Firewall GPO baseline","Lateral movement and unauthorised network access"),
    @("High","PowerShell logging - all 3 types","Forensic blind spots during incident response"),
    @("High","Advanced Audit Policies and log sizing","Loss of forensic evidence due to log overwrite"),
    @("Medium","Fine-grained password policies via PSO","Weak service account and admin passwords"),
    @("Medium","BitLocker policy for all endpoints","Physical device theft and data exposure"),
    @("Medium","USB and AutoRun control","USB-borne malware and insider data exfiltration"),
    @("Medium","WDAC deployment - start in Audit phase","Living-off-the-land attacks and ransomware"),
    @("Medium","gMSA for all service accounts","Service account credential theft and reuse"),
    @("Medium","RDP hardening with RestrictedAdmin","RDP brute-force and credential caching attacks"),
    @("Medium","Office macro hardening","Phishing and macro-based malware delivery"),
    @("Medium","Browser hardening - Edge and Chrome","Web-based malware and credential phishing")
)

# ===== SAVE =====
$path = "D:\AD\AD_GPO_COMPLETE_HARDENING.docx"
$doc.SaveAs([ref]$path, [ref]16)
$doc.Close()
$word.Quit()
[System.Runtime.Interopservices.Marshal]::ReleaseComObject($word) | Out-Null
Write-Output "Document saved: $path"
