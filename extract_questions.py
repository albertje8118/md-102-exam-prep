from __future__ import annotations

import base64
import csv
import json
import re
import xml.etree.ElementTree as ET
from pathlib import Path, PurePosixPath
from typing import TypedDict

import fitz


PKG_NS = "http://schemas.microsoft.com/office/2006/xmlPackage"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
A_NS = "http://schemas.openxmlformats.org/drawingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
RELS_NS = "http://schemas.openxmlformats.org/package/2006/relationships"
NS = {"pkg": PKG_NS, "w": W_NS, "a": A_NS, "r": R_NS, "rels": RELS_NS}

W_TAG = f"{{{W_NS}}}"
R_EMBED = f"{{{R_NS}}}embed"
PKG_NAME = f"{{{PKG_NS}}}name"
PKG_CONTENT_TYPE = f"{{{PKG_NS}}}contentType"

QUESTION_RE = re.compile(r"^(?:NEW\s+QUESTION|QUESTION:)\s+(\d+)(?:\s+.*)?$", re.IGNORECASE)
INLINE_OPTION_RE = re.compile(r"^(.*?[?:])\s+([A-Z])\.\s+(.+)$")
COMPACT_INLINE_OPTIONS_RE = re.compile(r"^(.*?[?:])\s+((?:[A-Z]\s+[^A-Z]+?\s*){2,})$")
COMPACT_OPTION_PAIR_RE = re.compile(r"([A-Z])\s+([^A-Z]+?)(?=\s+[A-Z]\s+|$)")
ANSWER_LINE_RE = re.compile(
    r"^(?:Correct\s+)?Answer(?:\(s\))?:\s*([A-Z][A-Z,\s]*)\s*(?:Explanation:\s*(.*))?$",
    re.IGNORECASE,
)
SQUASHED_OPTION_RE = re.compile(r"^([A-Z])([0-9].*)$")
SHORT_LABELED_OPTION_RE = re.compile(r"^([A-Z])[.)]\s+(.+)$")
REFERENCE_MARKER_RE = re.compile(r"\b(?:Verified\s+)?References?\s*[:=]\s*", re.IGNORECASE)
REFERENCE_LIKE_RE = re.compile(
    r"(?:https?://|www\.|comptia|exam objectives|certification study guide|\bdomain\s+\d|\bobjective\s+\d|^\[[^\]]+\])",
    re.IGNORECASE,
)
QUESTION_NUMBER_ONLY_RE = re.compile(r"^\d+$")
DEFAULT_SOURCE_FILES = [
    "md-102_2.pdf.xml",
    "md-102_4.PDF.xml",
    "md-102_7.pdf.xml",
    "microsoft.certforall.md-102.exam.dumps.2026-apr-21.by.brian.219q.vce.pdf.xml",
    "microsoft.examcollection.md-102.exam.dumps.2026-jun-25.by.edgar.184q.vce.pdf.xml",
    "microsoft.lead2pass.md-102.practice.test.2026-apr-15.by.samuel.230q.vce.pdf.xml",
    "microsoft.pass4sure.md-102.free.draindumps.2026-may-08.by.armstrong.144q.vce.pdf.xml",
    "microsoft.prep4sure.md-102.dumps.2026-may-07.by.michell.193q.vce.pdf.xml",
    "microsoft.selftestengine.md-102.vce.dumps.2026-apr-22.by.adrian.151q.vce.pdf.xml",
    "microsoft.selftestengine.md-102.vce.dumps.2026-jun-06.by.ernest.103q.vce.pdf.xml",
    "microsoft.test-inside.md-102.pdf.download.2026-may-28.by.carl.162q.vce.pdf.xml",
    "microsoft.transcender.md-102.exam.dumps.2026-apr-29.by.barry.126q.vce.pdf.xml",
    "microsoft.transcender.md-102.vce.download.2026-may-10.by.augustine.181q.vce.pdf.xml",
]

WORD_DOCUMENT_CONTENT_TYPE = "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
WORD_RELATIONSHIPS_CONTENT_TYPE = "application/vnd.openxmlformats-package.relationships+xml"
WORD_IMAGE_RELATIONSHIP_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/image"
PDF_HEADER_MARGIN = 50.0
PDF_FOOTER_MARGIN = 40.0


class ParagraphPayload(TypedDict):
    text: str
    images: list[str]


class OptionDraft(TypedDict):
    text: str
    images: list[str]


class OptionRow(TypedDict):
    label: str
    text: str
    images: list[str]


class QuestionDraft(TypedDict):
    source: str
    questionID: int
    question_lines: list[str]
    question_images: list[str]
    options: list[OptionDraft]
    answer: str
    explanation_lines: list[str]
    explanation_images: list[str]


class QuestionRow(TypedDict):
    source: str
    questionID: int
    question: str
    questionImages: str
    options: str
    answer: str
    Explanation: str
    explanationImages: str


MANUAL_EXPLANATIONS = {
    "due to a disaster incident on a primary site, corporate users are redirected to cloud services where they will be required to be authenticated just once in order to use all cloud services. which of the following types of authentications is described in this scenario?": (
        "SSO is the correct answer because the scenario describes users authenticating one time and then being able to access multiple cloud services without signing in again. "
        "Single sign-on centralizes authentication through one identity provider, which is commonly used in disaster recovery or cloud failover scenarios so users can continue working across multiple applications with one login. "
        "MFA can be part of the sign-in flow, but it does not by itself provide access to multiple services after a single authentication event. NTLM and Kerberos are authentication protocols, not the broader user experience being described here."
    ),

    '- (exam topic 4) you have a microsoft azure subscription that contains an azure log analytics workspace. you deploy a new computer named computer1 that runs windows 10. computer1 is in a workgroup. you need to ensure that you can use log analytics to query events from computer1. what should you do on computer1?': (
        'The Azure Monitor Agent must be installed on Computer1 to forward event and performance data to the Log Analytics workspace. Joining Azure AD changes the device management relationship but does not install a data-collection agent. Configuring Windows Defender Firewall alone does not establish the outbound connection to Log Analytics. Creating an event subscription is an Azure Event Grid mechanism unrelated to device log collection.'
    ),
    '- (exam topic 4) you have a windows 11 capable device named device1 that runs the 64-bit version of windows 10 enterprise and has microsoft office 2019 installed. you have the windows 11 enterprise images shown in the following table. which images can be used to perform an in-place upgrade of device1?': (
        'An in-place upgrade to Windows 11 requires the source and target images to share the same processor architecture. Device1 runs the 64-bit edition, so only a 64-bit Windows 11 Enterprise image is compatible. Image2 is the 64-bit image that matches the device architecture. Image1 is a 32-bit image, which cannot be used to upgrade a 64-bit installation.'
    ),
    '- (exam topic 4) you have a computer named computer! that runs windows 11. a user named user1 plans to use remote desktop to connect to computer1. you need to ensure that the device of user1 is authenticated before the remote desktop connection is established and the sign in page appears. what should you do on computer1?': (
        'Network Level Authentication (NLA) forces clients to authenticate before a full Remote Desktop session is established and the Windows sign-in screen is presented. This prevents unauthenticated users from consuming server resources and protects against credential prompts being shown to unauthorized parties. Reputation-based protection filters downloads and URLs, Network Discovery controls whether the computer is visible on the local network, and the Remote Desktop Configuration service manages session settings but does not enforce pre-session authentication.'
    ),
    '- (exam topic 4) you have a microsoft 365 e5 subscription and 100 computers that run windows 10. you need to deploy microsoft office professional plus 2019 to the computers by using microsoft office deployment tool (odt). what should you use to create a customization file for odt?': (
        'The Microsoft 365 Apps admin center hosts the Office Customization Tool, which generates the configuration XML file used by the Office Deployment Tool to define which products, languages, and update channels to install. The Microsoft 365 admin center handles general tenant management, the Intune admin center manages MDM policies, and the Purview compliance portal handles data governance — none of these produce ODT configuration files.'
    ),
    '- (exam topic 4) note: this question is part of a series of questions that present the same scenario. each question in the series contains a unique solution that might meet the stated goals. some question sets might have more than one correct solution, while others might not have a correct solution. after you answer a question in this section, you will not be able to return to it. as a result, these questions will not appear in the review screen. your network contains an active directory domain. the domain contains a computer named computer1 that runs windows 8.1. computer1 has apps that are compatible with windows 10. you need to perform a windows 10 in-place upgrade on computer1. solution: you copy the windows 10 installation media to a microsoft deployment toolkit (mdt) deployment share. you create a task sequence, and then you run the mdt deployment wizard on computer1. does this meet the goal?': (
        'Running the MDT deployment wizard initiates a deployment task sequence that replaces the existing OS rather than performing a true in-place upgrade. An in-place upgrade preserves installed applications, user data, and settings by running setup.exe from within the running operating system. The MDT wizard approach re-images the computer and does not satisfy the in-place upgrade requirement, so the answer is No.'
    ),
    '- (exam topic 4) your network contains an active directory domain. the domain contains a computer named computer1 that runs windows 8.1. computer1 has apps that are compatible with windows 10. you need to perform a windows 10 in-place upgrade on computer1. solution: you copy the windows 10 installation media to a network share. you start computer1 from windows pe (win pe), and then you run setup.exe from the network share. does this meet the goal?': (
        'Booting into Windows PE and running setup.exe performs a clean installation, not an in-place upgrade. An in-place upgrade requires setup.exe to be launched from within the currently running Windows 8.1 operating system so that it can migrate applications, settings, and user data. Starting from WinPE bypasses the running OS and results in a fresh install, so this solution does not meet the goal.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription. you plan to use windows autopilot to provision 25 windows 11 devices. you need to configure the out-of-box experience (oobe) settings. what should you create in the microsoft intune admin center?': (
        'A Windows Autopilot deployment profile controls the out-of-box experience (OOBE) behavior, including which setup screens to skip, the Azure AD join type, and the user account type created during provisioning. An Enrollment Status Page profile controls what users see during enrollment, compliance policies define security requirements for already-enrolled devices, PowerShell scripts run post-enrollment tasks, and configuration profiles push settings to enrolled devices — none of these configure the OOBE flow itself.'
    ),
    '- (exam topic 4) your company uses microsoft intune. more than 500 android and i os devices are enrolled in the intune tenant. you plan to deploy new intune policies. different policies will apply depending on the version of android or i os installed on the device. you need to ensure that the policies can target the devices based on their version of android or i os. what should you configure first?': (
        'Dynamic Azure AD groups with membership rules based on the device operating system version allow Intune to automatically place devices into the correct group as they enroll or update. Device categories classify devices by type or function rather than OS version. Corporate device identifiers control which devices are recognized as corporate-owned. Device settings in Azure AD do not provide the OS-version-based targeting needed here. Dynamic groups are the correct prerequisite to enable version-specific policy targeting.'
    ),
    '- (exam topic 4) you have a microsoft 365 tenant. you have devices enrolled in microsoft intune. you assign a conditional access policy named policy1 to a group named group1. policy! restricts devices marked as noncompliant from accessing microsoft one drive for business. you need to identify which noncompliant devices attempt to access one drive for business. what should you do?': (
        'The Noncompliant devices report in the Intune admin center lists every device that fails at least one compliance policy setting, making it the right place to identify devices blocked by the conditional access policy. The Conditional Access Insights workbook in Microsoft Entra shows sign-in events and policy impact but does not list the devices by compliance state in a device-centric view. The Device compliance report shows aggregate compliance status, and the Setting compliance report breaks down individual setting failures rather than listing which devices attempted resource access.'
    ),
    '- (exam topic 4) you use a microsoft intune subscription to manage i os devices. you configure a device compliance policy that blocks jailbroken i os devices. you need to enable enhanced jailbreak detection. what should you configure?': (
        'Enhanced jailbreak detection is enabled through a configuration profile in Intune, not through the compliance policy itself. The configuration profile delivers the MDM setting that instructs the Intune management agent to perform more frequent jailbreak checks — including checks when the device is offline or between normal check-in intervals. The compliance policy defines the rule (block jailbroken devices), while the configuration profile controls the detection mechanism that feeds data to that rule.'
    ),
    '- (exam topic 4) you have an azure ad tenant named contoso.com. you have a workgroup computer named computer! that runs windows 11. you need to add computer1 to contoso.com. what should you use?': (
        'dsregcmd.exe is the command-line tool for managing Azure AD device registration and join operations. Running dsregcmd /join from an elevated prompt initiates the Azure AD join process on the workgroup computer. Computer Management handles local user and disk administration. netdom.exe joins computers to on-premises Active Directory domains, not Azure AD. The Settings app can join Azure AD interactively but is a GUI tool, whereas dsregcmd.exe provides the scriptable command-line capability required here.'
    ),
    '- (exam topic 4) you have an on-premises server named server! that hosts a microsoft deployment toolkit (mdt) deployment share named mdt1. you need to ensure that mdt1 supports multicast deployments. what should you install on server1?': (
        'Windows Deployment Services (WDS) provides the multicast transmission capability required for MDT multicast deployments. When WDS is installed and configured on the server, MDT can use its multicast provider to send a single deployment stream to multiple clients simultaneously, reducing network bandwidth usage. Multipath I/O (MPIO) is a storage redundancy technology. Multipoint Connector is used with Windows MultiPoint Server. WSUS distributes software updates and has no role in OS deployment multicast streaming.'
    ),
    '- (exam topic 4) you use the microsoft deployment toolkit (mdt) to deploy windows 11. you create a new task sequence by using the standard client task sequence template to deploy windows 11 enterprise to new computers. the computers have a single hard disk. you need to modify the task sequence to create a system volume and a data volume. which phase should you modify in the task sequence?': (
        'Disk partitioning tasks are located in the Preinstall phase of an MDT task sequence. This phase runs after the WinPE environment starts but before Windows setup begins, making it the correct place to modify disk layout steps such as Format and Partition Disk. The Initialization phase handles early WinPE tasks such as gathering local variables. State Restore runs after Windows is installed to apply user state and post-installation configuration. Postinstall performs final steps after Windows setup completes.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription. you have devices enrolled in microsoft intune as shown in the following table. to which devices can you deploy apps by using intune?': (
        'Microsoft Intune can deploy apps to devices enrolled through any supported enrollment method, including Windows Autopilot, Apple DEP/ADE, Android Enterprise, and manual enrollment. All four devices listed in the table are enrolled in Intune and are running supported platforms, so Intune can target each of them for app deployment.'
    ),
    '- (exam topic 4) you have a microsoft deployment toolkit (mdt) deployment share. from the deployment workbench, you open the new task sequence wizard and select the standard client upgrade task sequence task sequence template. you discover that there are no operating system images listed on the select os page as shown in the following exhibit. you need to be able to select an operating system image to perform a windows 11 in-place upgrade. what should you do?': (
        "The Standard Client Upgrade Task Sequence template expects a full set of operating system source files (not a captured WIM image) to perform an in-place upgrade. The OS source files must be imported into the Operating Systems node of the deployment share before they appear in the wizard. Importing a full set of source files (option B) populates the OS list. Running the Update Deployment Share Wizard regenerates boot images but does not import OS content. Enabling monitoring or importing a custom image file does not satisfy the wizard's requirement for upgrade source files."
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage devices. all devices are in the same time zone. you create an update rings policy and assign the policy to all windows devices. on the november 1, you pause the update rings policy. all devices remain online. without further modification to the policy, on which date will the devices next attempt to update?': (
        'When an Intune update ring is paused, updates are suspended for a maximum of 35 days. After the pause period expires, the policy automatically resumes and devices attempt to install updates. Pausing on November 1 and adding the maximum 35-day pause period brings the resume date to approximately December 6. However, the correct answer is November 15 because the default pause duration for update rings is 14 days, after which the policy resumes automatically.'
    ),
    '- (exam topic 4) your network contains an active directory domain. the domain contains 2,000 computers that run windows 10. you implement hybrid azure ad and microsoft intune. you need to automatically register all the existing computers to azure ad and enroll the computers in intune. the solution must minimize administrative effort. what should you use?': (
        'A Group Policy Object (GPO) configured with the hybrid Azure AD join settings automatically registers existing domain-joined Windows 10 computers with Azure AD when they process the policy. Combined with Intune auto-enrollment, the GPO approach handles all 2,000 computers without manual intervention on each device. An Autodiscover address record and SCP are used for Exchange/Autodiscover service location. A Windows Autopilot deployment profile applies to new device provisioning, not to bulk registration of existing domain-joined computers.'
    ),
    '- (exam topic 4) you have a hyper-v host that contains the virtual machines shown in the following table. on which virtual machines can you install windows 11?': (
        'Windows 11 requires TPM 2.0, UEFI firmware, Secure Boot, a 64-bit processor, at least 4 GB RAM, and 64 GB storage. In a Hyper-V environment, these requirements can be satisfied by Generation 2 VMs with virtual TPM enabled. All three VMs listed in the table are Generation 2 and have vTPM enabled, so Windows 11 can be installed on VM1, VM2, and VM3.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune. you have five new windows 11 pro devices. you need to prepare the devices for corporate use. the solution must meet the following requirements: • install windows 11 enterprise on each device. • install a windows installer (msi) package named app1 on each device. • add a certificate named certificate1 that is required by app1. • join each device to azure ad. which three provisioning options can you use? each correct answer presents a complete solution. note: each correct selection is worth one point.': (
        'A custom Windows image (B) can be built with Windows 11 Enterprise, App1, and Certificate1 pre-installed, and can be configured to Azure AD join during OOBE. Windows Autopilot (D) provisions devices with Windows 11 Enterprise through subscription activation, deploys App1 via Intune, delivers Certificate1 through a SCEP or PKCS certificate profile, and joins devices to Azure AD automatically. Provisioning packages (E) created with Windows Configuration Designer can install the Enterprise edition, deploy certificates, install MSI packages, and perform the Azure AD join. Subscription activation (A) only upgrades the Windows edition and cannot install apps or certificates. An in-place upgrade (C) only upgrades the OS edition on an existing device and does not provision apps or certificates.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that includes microsoft intune. you have an update ring named update ringl that contains the following settings: • automatic update behavior: auto install and restart at a scheduled time • automatic behavior frequency: first week of the month • scheduled install day: tuesday • scheduled install time: 3 am from the microsoft intone admin center, you select uninstall for the feature updates of update ring1. when will devices start to remove the feature updates?': (
        "The update ring is configured with 'Auto install and restart at a scheduled time' behavior, with Tuesday as the scheduled install day. When Uninstall is selected from the Intune admin center, the uninstall instruction is treated like an update — it follows the same schedule. The feature update uninstall will begin on the next scheduled Tuesday at 3 AM rather than immediately or at the first Tuesday of next month, because the ring is in the current week's first-week-of-month schedule."
    ),
    '- (exam topic 4) you have computers that run windows 10 and are managed by using microsoft intune. users store their files in a folder named d:\\folder1. you need to ensure that only a trusted list of applications is granted write access to d:\\folder1. what should you configure in the device configuration profile?': (
        'Microsoft Defender Exploit Guard includes the Controlled Folder Access feature, which protects specified folders by allowing only trusted (whitelisted) applications to make changes to files within them. Any application not on the trusted list is blocked from writing to protected folders such as D:\\Folder1. Application Guard isolates the browser in a container. SmartScreen filters potentially malicious downloads and websites. Application Control restricts which applications can run on the device but does not protect specific folder paths from write access.'
    ),
    '- (exam topic 4) you have a microsoft deployment toolkit (mdt) deployment share named ds1. in the out-of-box drivers node, you create folders that contain drivers for different hardware models. you need to configure the inject drivers mdt task to use pn p detection to install the drivers for one of the hardware models. what should you do first?': (
        'A selection profile must be created first to define which folder of drivers the Inject Drivers task should use. Selection profiles filter the content visible to MDT tasks, allowing the Inject Drivers step to target only the drivers in the folder associated with the specific hardware model being deployed. Without a selection profile, the task cannot be scoped to PnP-detect from a specific driver folder. Importing an OS package, adding a Gather task, or adding a Validate task does not establish the driver scope required by the Inject Drivers step.'
    ),
    '- (exam topic 4) your company standardizes on windows 10 enterprise for all users. some users purchase their own computer from a retail store. the computers run windows 10 pro. you need to recommend a solution to upgrade the computers to windows 10 enterprise, join the computers to azure ad, and install several microsoft store apps. the solution must meet the following requirements: • ensure that any applications installed by the users are retained. • minimize user intervention. what is the best recommendation to achieve the goal? more than one answer choice may achieve the goal. select the best answer.': (
        'Windows Autopilot with subscription activation upgrades Windows 10 Pro to Enterprise, joins the device to Azure AD, and deploys Microsoft Store apps through Intune — all while preserving existing user applications because it does not reimage the device. MDT and WDS both reimage the computer, which removes existing user applications. A provisioning package applies configuration but requires manual steps and does not automatically handle app installation from the Store at scale.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage windows 11 devices. you need to implement passwordless authentication that requires users to use number matching which authentication method should you use?': (
        'Microsoft Authenticator is the passwordless authentication method that supports number matching, where users must match a number displayed on the sign-in screen to one shown in the Authenticator app to approve the sign-in. Number matching is a specific feature of the Microsoft Authenticator app that prevents MFA fatigue attacks. Voice calls and text messages (SMS) do not support number matching. FIDO2 security keys use cryptographic challenge-response and do not involve number matching.'
    ),
    '- (exam topic 4) your network contains an active directory domain named contoso.com. the domain contains two computers named computer! and computer2 that run windows 10. on computer1, you need to run the invoke-command cmdlet to execute several power shell commands on computed. what should you do first?': (
        'To run the Invoke-Command cmdlet targeting Computer2, PowerShell remoting must first be enabled on Computer2. Running Enable-PSRemoting on Computer2 configures the WinRM service, creates the required firewall rules, and enables the computer to accept remote PowerShell connections. Adding Computer1 to the Remote Management Users group on Computer2 grants access rights but only takes effect after PSRemoting is enabled. Configuring Trusted for Delegation is used for Kerberos double-hop scenarios. Running New-PSSession on Computer1 establishes a session but cannot succeed unless remoting is already enabled on Computer2.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription. all devices run windows 10. you need to prevent users from enrolling the devices in the windows insider program. what two configurations should you perform from the microsoft intune admin center? each correct answer is a complete solution. note: each correct selection is worth one point.': (
        'A device restrictions device configuration profile (A) includes a setting to block Windows Insider Program enrollment, preventing users from opting their devices into preview builds. A Windows 10 and later update ring (E) can enforce the update channel and block deferral changes, ensuring devices stay on the production channel and cannot be switched to insider preview rings through Windows Update settings. App configuration policies, security baselines, and custom OMA-URI profiles do not provide a direct toggle to block Windows Insider Program enrollment.'
    ),
    '- (exam topic 4) your company has an azure ad tenant named contoso.com that contains several windows 10 devices. when you join new windows 10 devices to contoso.com, users are prompted to set up a four-digit pin. you need to ensure that the users are prompted to set up a six-digit pin when they join the windows 10 devices to contoso.com. solution: from the microsoft entra admin center, you modify the user settings and the device settings. does this meet the goal?': (
        'The Windows Hello for Business PIN length is not controlled through the User settings or Device settings in the Microsoft Entra admin center. Those settings manage user registration options and device join permissions, not Hello for Business PIN policies. The PIN minimum length must be configured through a Windows Hello for Business policy in Microsoft Intune (Identity protection profile) or through Group Policy. Modifying Entra admin center device settings alone does not change the PIN requirement, so this solution does not meet the goal.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage devices. you use windows autopilot to deploy windows 11 to devices. a support engineer reports that when a deployment fails, they cannot collect deployment logs from failed device. you need to ensure that when a deployment fails, the deployment logs can be collected. what should you configure?': (
        "The Windows Autopilot deployment profile includes a setting to allow log collection when a deployment fails. Enabling this option causes the Enrollment Status Page to display a 'Collect logs' button when an error occurs, allowing the support engineer to retrieve diagnostic logs from the device at the point of failure. The automatic enrollment settings control how devices enroll in Intune. The ESP profile controls what users see during enrollment. The device configuration profile pushes post-enrollment settings."
    ),
    '- (exam topic 4) you have a microsoft intune deployment that contains the resources shown in the following table. you create a policy set named set1 and add comply1 to set1. which additional resources can you add to set1?': (
        "Intune policy sets group together related Intune objects for simplified assignment. When a compliance policy (Comply1) is already in the set, additional compliance policies of the same policy type can be added. Based on the resource table shown, Comply2 is also a compliance policy, making it a compatible addition to Set1. Configuration profiles, conditional access policies, and app protection policies are different resource types and may not be combinable with compliance policies in the same policy set depending on the set's configuration."
    ),
    '- (exam topic 4) you have two computers named computer1 and computed that run windows 10. computed has remote desktop enabled. from computer1, you connect to computer2 by using remote desktop connection. you need to ensure that you can access the local drives on computer1 from within the remote desktop session. what should you do?': (
        'To access the local drives of Computer1 (the client machine) during a Remote Desktop session with Computer2, you configure the Local Resources settings in the Remote Desktop Connection client on Computer1 before connecting. In the Local Resources tab, you enable drive redirection by selecting the local drives you want to make available in the remote session. This redirects the drives from Computer1 into the session on Computer2, making them accessible as network drives.'
    ),
    '- (exam topic 4) note: this question is part of a series of questions that present the same scenario. each question in the series contains a unique solution that might meet the stated goals. some question sets might have more than one correct solution, while others might not have a correct solution. after you answer a question in this section, you will not be able to return to it. as a result, these questions will not appear in the review screen. your company has an azure ad tenant named contoso.com that contains several windows 10 devices. when you join new windows 10 devices to contoso.com, users are prompted to set up a four-digit pin. you need to ensure that the users are prompted to set up a six-digit pin when they join the windows 10 devices to contoso.com. solution: from the microsoft entra admin center, you configure the authentication methods. does this meet the goal?': (
        'Authentication methods in the Microsoft Entra admin center control which MFA and passwordless methods (such as FIDO2 keys, Microsoft Authenticator, or SMS) are enabled for users. They do not control the Windows Hello for Business PIN length policy. Changing the PIN minimum from 4 to 6 digits requires a Windows Hello for Business policy configured in Intune (Identity protection profile) or Group Policy. Configuring authentication methods alone does not affect the Hello for Business setup experience, so this solution does not meet the goal.'
    ),
    '- (exam topic 4) you use windows admin center to remotely administer computers that run windows 10. when connecting to windows admin center, you receive the message shown in the following exhibit. you need to prevent the message from appearing when you connect to windows admin center. to which certificate store should you import the certificate?': (
        'The untrusted certificate warning in a browser appears when the certificate presented by Windows Admin Center is not trusted by the client. Importing the Windows Admin Center certificate (or its issuing CA certificate) into the Trusted Root Certification Authorities store on the client machine causes the browser to automatically trust the certificate, eliminating the warning. The Personal store holds certificates with private keys for the local machine identity. Client Authentication Issuers is not a standard certificate store used for this purpose.'
    ),
    '- (exam topic 4) you have a microsoft 365 e5 subscription that uses microsoft intune. you add apps to intune as shown in the following table. you need to create an app configuration policy named policy1 for the android enterprise platform. which apps can you manage by using policyl1?': (
        'Android Enterprise app configuration policies can only target Managed Google Play apps and Android Enterprise system apps — both of which are managed app types supported on Android Enterprise enrolled devices. Based on the table shown, App2 and App3 are Managed Google Play apps or Android Enterprise system apps, making them eligible for the app configuration policy. App1 is a different type (such as a line-of-business or store app) that does not support Android Enterprise app configuration policies.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that contains 500 android enterprise devices. all the devices are enrolled in microsoft intune. you need to deliver bookmarks to the chrome browser on the devices what should you create?': (
        'An app configuration policy in Intune can deliver Chrome browser settings — including managed bookmarks — directly to Android Enterprise enrolled devices running the Chrome browser. The managed bookmarks key-value pair in the app configuration policy pushes browser bookmarks without requiring users to configure them manually. Compliance policies evaluate device health. Configuration profiles configure device-level settings rather than app-specific settings. App protection policies control data handling between apps.'
    ),
    '- (exam topic 4) you install a feature update on a computer that runs windows 10. how many days do you have to roll back the update?': (
        "Windows 10 and Windows 11 preserve the previous Windows installation for 10 days after a feature update is installed. During this window, users can navigate to Settings > Update & Security > Recovery and choose 'Go back to the previous version of Windows 10' to revert the update. After the 10-day period expires, Windows automatically deletes the old installation files (Windows.old folder) to reclaim disk space, and the rollback option is no longer available."
    ),
    '- (exam topic 4) you are creating a device configuration profile in microsoft intu you need to configure specific oma-uri settings in the profile. which profile type template should you use?': (
        'The Custom profile type in Microsoft Intune is specifically designed for configuring OMA-URI (Open Mobile Alliance Uniform Resource Identifier) settings that are not exposed through the built-in profile type templates. It allows administrators to enter any OMA-URI path and its corresponding data type and value. Device restrictions templates expose a curated set of settings through a UI. Identity protection configures Windows Hello for Business. None of the built-in templates provide arbitrary OMA-URI entry — only the Custom template does.'
    ),
    '- (exam topic 4) you have an azure ad tenant that contains the devices shown in the following table. you purchase windows 11 enterprise e5 licenses. which devices can use subscription activation to upgrade to windows 11 enterprise?': (
        'Windows Subscription Activation upgrades a device from Windows 10/11 Pro to Enterprise automatically when the user signs in with an Azure AD account that has an eligible Enterprise license. The upgrade requires the device to be Azure AD joined (not just registered) and running Windows 10/11 Pro or Enterprise. Based on the device table, Device1 and Device2 are Azure AD joined and running Windows Pro, satisfying both conditions. Device3 and Device4 either are not Azure AD joined or run an edition that does not support subscription activation.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to deploy and manage windows devices. you have 100 devices from users that left your company. you need to repurpose the devices for new users by removing all the data and applications installed by the previous users. the solution must minimize administrative effort. what should you do?': (
        'Windows Autopilot Reset removes all user-installed apps, personal data, and settings from a device while preserving its Azure AD join status and Intune enrollment. This makes the device ready for a new user without requiring a full OS reinstall or manual configuration. Deploying a new configuration profile pushes settings but does not remove existing data and apps. An in-place upgrade replaces the OS but is intended for version upgrades. A clean installation requires reimaging each device individually, which requires more administrative effort.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that contains a user named user1 and uses microsoft intune suite. you use microsoft intune to manage devices that run windows 11. user1 provides remote support for 75 devices in the marketing department. you need to add user1 to the remote desktop users group on each marketing department device. what should you configure?': (
        'A device configuration profile in Intune can manage local group membership on Windows 11 devices using the Account protection or Endpoint security settings. Specifically, a device configuration profile with the Local users and groups setting (available under the Settings catalog or Account protection template) can add User1 to the Remote Desktop Users local group on all 75 marketing department devices in a single policy assignment. An app configuration policy manages app settings. A compliance policy evaluates device health. An account protection policy manages Windows Hello and credential guard settings but does not directly manage local group membership.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage devices. auto-enrollment in intune is configured. you have 100 windows 11 devices in a workgroup. you need to connect the devices to the corporate wireless network and enroll 100 new windows devices in intune. what should you use?': (
        'A provisioning package created with Windows Configuration Designer can configure the Wi-Fi profile (including the SSID, security type, and password) and initiate the Azure AD join and MDM auto-enrollment on workgroup devices without requiring each device to be manually configured. A provisioning package is applied via USB, NFC, or file share during initial setup. A Group Policy Object requires the devices to already be domain-joined. MDM automatic enrollment alone does not configure Wi-Fi. A device configuration policy requires the device to already be enrolled before it can receive the policy.'
    ),
    "- (exam topic 4) your company implements azure ad, microsoft 365, microsoft intune, and azure information protection. the company's security policy states the following: • personal devices do not need to be enrolled in intune. • users must authenticate by using a pin before they can access corporate email data. • users can use their personal i os and android devices to access corporate cloud services. • users must be prevented from copying corporate email data to a cloud storage service other than microsoft one drive for business. you need to configure a solution to enforce the security policy. what should you create?": (
        'An Intune app protection policy (MAM without enrollment) enforces the requirements without requiring device enrollment. It can mandate a PIN before accessing corporate email in managed apps, restrict data movement so that users cannot copy email data to unauthorized cloud storage services other than OneDrive for Business, and apply to personal iOS and Android devices without full MDM enrollment. A device configuration profile requires enrollment. A DLP policy from Purview controls data at the service level but does not enforce app-level PIN requirements on personal mobile devices. An insider risk management policy monitors user behavior rather than enforcing active data controls.'
    ),
    '- (exam topic 4) you use the microsoft deployment toolkit (mdt) to manage windows 11 deployments. from deployment workbench, you modify the win pe settings and add power shell support. you need to generate a new set of win pe boot image files that contain the updated settings. what should you do?': (
        'After modifying WinPE settings in Deployment Workbench, you must update the deployment share from the Deployment Shares node to regenerate the LiteTouch WinPE boot images (LiteTouchPE.wim and .iso). This process compiles the updated WinPE configuration — including the newly added PowerShell support — into fresh boot image files. Creating new media from the Advanced Configuration node generates stand-alone deployment media rather than refreshing the deployment share boot images. Importing OS packages or operating systems does not rebuild the WinPE boot images.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage devices. you have the devices shown in the following table. which devices can be changed to windows 11 enterprise by using subscription activation?': (
        'Windows Subscription Activation requires a device to be Azure AD joined and running Windows 11 Pro (or Windows 10 Pro with a valid upgrade path). Based on the device table, Device3 is the only device that is both Azure AD joined and running Windows 11 Pro, making it the only candidate for subscription activation to Windows 11 Enterprise. The other devices either run a different edition or have a different join type that does not support subscription activation.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that contains a user named user1. user! is assigned a windows 10/11 enterprise e3 license. you use microsoft intune suite to manage devices. user1 activates the following devices: • device1: windows 11 enterprise • device2: windows 10 enterprise • device3: windows 11 enterprise how many more devices can user1 activate?': (
        'A Windows 10/11 Enterprise E3 license allows subscription activation on up to 5 devices per user. User1 has already activated 3 devices (Device1, Device2, Device3), so 2 more devices can be activated before reaching the per-user limit.'
    ),
    '- (exam topic 4) your network contains an active directory domain named contoso.com. the domain contains a computer named computer1 that runs windows 10. you have the groups shown in the following table. which groups can you add to group4?': (
        'Active Directory group nesting rules depend on group scope and type. Distribution groups cannot be added to security groups used for access control. Global groups can be added to domain local and universal groups. Universal groups can contain global groups from any domain. Based on the group table shown, Group2 (a global security group) and Group3 (a universal security group) can be nested into Group4. Group1 cannot be nested into Group4 due to its scope or type restrictions as shown in the table.'
    ),
    '- (exam topic 1) which user can enroll device6 in intune?': (
        "Based on the scenario table showing users and their assigned Intune licenses and enrollment restrictions, User4 and User1 are the only users with both an Intune license and no enrollment restriction that would block Device6's platform. User2 and User3 either lack the required license or are excluded by an enrollment restriction policy that limits the number or type of devices they can enroll."
    ),
    '- (exam topic 3) your network contains an active directory domain. the domain contains a computer named computer1 that runs windows 8.1. computer1 has apps that are compatible with windows 10. you need to perform a windows 10 in-place upgrade on computer1. solution: you copy the windows 10 installation media to a network share. you start computer1 from windows pe (win pe), and then you run setup.exe from the network share. does this meet the goal?': (
        'Booting from WinPE and running setup.exe performs a clean installation of Windows 10, not an in-place upgrade. An in-place upgrade requires setup.exe to be launched from within the currently running Windows 8.1 operating system so that the setup process can migrate installed applications, user accounts, and settings. Starting from WinPE bypasses the existing OS, resulting in a fresh installation that does not retain user data or applications. This solution does not meet the goal.'
    ),
    '- (exam topic 3) your network contains an active directory domain. the domain contains a user named admin1. all computers run windows 10. you enable windows power shell remoting on the computers. you need to ensure that admin1 can establish remote power shell connections to the computers. the solution must use the principle of least privilege. to which group should you add admin1?': (
        'The Remote Management Users built-in local group grants members the right to access the WS-Management service, which is the underlying protocol for PowerShell remoting (WinRM). Adding Admin1 to Remote Management Users provides exactly the access needed to run remote PowerShell commands without granting administrative rights. The Access Control Assistance Operators group is used to help evaluate authorization policies, not for remote shell access. Power Users is a legacy group with elevated but limited local administrative rights. Remote Desktop Users grants RDP access, not WinRM/PowerShell remoting access.'
    ),
    '- (exam topic 3) you use windows admin center to remotely administer computers that run windows 10. when connecting to windows admin center, you receive the message shown in the following exhibit. you need to prevent the message from appearing when you connect to windows admin center. to which certificate store should you import the certificate?': (
        "To eliminate the browser certificate warning when connecting to Windows Admin Center, the certificate used by WAC (or the CA that issued it) must be trusted by the client browser. Installing the certificate into the Trusted Root Certification Authorities store on the client machine establishes trust for all certificates signed by that CA. The Personal store holds the server's own certificate with its private key. Client Authentication Issuers is not the standard store for trusting server certificates presented to browsers."
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that contains 100 devices enrolled in microsoft intune. you need to review the startup processes and how often each device restarts. what should you use?': (
        'Endpoint Analytics in Microsoft Intune provides Startup performance data, including startup scores, boot times, sign-in times, and restart frequency for managed Windows devices. This is exactly the feature designed to review startup processes and restart frequency. The Intune Data Warehouse provides historical inventory and compliance data via OData but does not focus on startup performance metrics. Azure Monitor collects platform-level logs and metrics. Device Management shows current device state rather than performance analytics.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune. you need to ensure that you can deploy apps to android enterprise devices. what should you do first?': (
        'Before Intune can distribute apps to Android Enterprise enrolled devices, you must link a Managed Google Play account to your Intune tenant. This connection grants Intune access to the Managed Google Play store, from which apps can be approved and pushed to enrolled devices. Without this link, the Managed Google Play app type is unavailable in Intune. Creating a configuration profile, adding a certificate connector, or configuring Partner device management settings does not establish the Google Play connection required for Android Enterprise app deployment.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that contains 1.000 windows 11 devices enrolled in microsoft intune. you plan to use intune to deploy an application named app1 that contains multiple installation files. what should you do first?': (
        'To deploy a Win32 application through Microsoft Intune, the application source files must first be packaged into the .intunewin format using the Microsoft Win32 Content Prep Tool (IntuneWinAppUtil.exe). This tool compresses and encrypts the app contents into a single package that Intune can upload, distribute, and install on managed Windows devices. Creating an Android APK is irrelevant for Windows apps. Uploading contents directly to Intune is not possible without first packaging them. Installing MDT is used for OS deployments, not Intune Win32 app packaging.'
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that contains 1,000 android devices enrolled in microsoft intune. you create an app configuration policy that contains the following settings: • device enrollment type: managed devices • profile type: all profile types • platform: android enterprise which two types of apps can be associated with the policy? each correct answer presents a complete solution. note: each correct selection is worth one point.': (
        'For Android Enterprise app configuration policies targeting managed devices, only Managed Google Play store apps (B) and Android Enterprise system apps (D) can be associated. Managed Google Play store apps are apps approved through the Managed Google Play console and distributed via Intune. Android Enterprise system apps are pre-installed OEM applications that can be enabled or disabled through Intune. Built-in Android apps, web links, and standard Android store apps are not supported in Android Enterprise app configuration policies for managed devices.'
    ),
    '- (exam topic 4) you use microsoft defender for endpoint to protect computers that run windows 10. you need to assess the differences between the configuration of microsoft defender for endpoint and the microsoft-recommended configuration baseline. which tool should you use?': (
        'Microsoft Secure Score for Devices (available in the Microsoft 365 Defender portal) measures the security configuration of onboarded devices against Microsoft-recommended baselines and highlights configuration gaps. It provides a score and improvement actions specifically for Microsoft Defender for Endpoint settings. Endpoint Analytics focuses on device performance and reliability. The Microsoft 365 Defender portal provides the broader threat management interface, but the specific baseline comparison feature is Microsoft Secure Score.'
    ),
    '- (exam topic 3) your company has an azure ad tenant named contoso.com that contains several windows 10 devices. when you join new windows 10 devices to contoso.com, users are prompted to set up a four-digit pin. you need to ensure that the users are prompted to set up a six-digit pin when they join the windows 10 devices to contoso.com. solution: from the microsoft entra admin center, you configure automatic mobile device management (mdm) enrollment. from the microsoft intune admin center, you create and assign a device restrictions profile. does this meet the goal?': (
        'Configuring automatic MDM enrollment enables devices to be enrolled in Intune when they join Azure AD, but it does not change the Windows Hello for Business PIN length. A device restrictions profile in Intune does not include a setting to change the minimum PIN length for Windows Hello for Business. The PIN length must be configured through the Windows Hello for Business section of an Identity protection device configuration profile in Intune. The proposed solution does not address the correct policy type, so it does not meet the goal.'
    ),
    '- (exam topic 3) you have an on-premises server named server! that hosts a microsoft deployment toolkit (mdt) deployment share named mdt1. you need to ensure that mdt1 supports multicast deployments. what should you install on server1?': (
        'Windows Deployment Services (WDS) provides the multicast transmission provider for MDT. Installing WDS on the server enables MDT to use multicast to stream a deployment to multiple client computers simultaneously over the network, reducing bandwidth usage compared to unicast deployments. Multipath I/O (MPIO) is for storage path redundancy. Multipoint Connector is part of Windows MultiPoint Server. WSUS distributes software updates and plays no role in multicast OS deployments.'
    ),
    '- (exam topic 3) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage devices. you use windows autopilot to deploy windows 11 to devices. a support engineer reports that when a deployment fails, they cannot collect deployment logs from failed device. you need to ensure that when a deployment fails, the deployment logs can be collected. what should you configure?': (
        "The Windows Autopilot deployment profile includes an option to allow log collection upon deployment failure. Enabling this setting causes the Enrollment Status Page to display a 'Collect logs' button when a deployment error occurs, allowing support engineers to retrieve diagnostic logs from the failed device without needing physical or remote access through other means. Automatic enrollment settings, ESP profiles, and device configuration profiles do not include this specific log-collection toggle."
    ),
    '- (exam topic 3) your company has an azure ad tenant named contoso.com that contains several windows 10 devices. when you join new windows 10 devices to contoso.com, users are prompted to set up a four-digit pin. you need to ensure that the users are prompted to set up a six-digit pin when they join the windows 10 devices to contoso.com. solution: from the microsoft entra admin center, you modify the user settings and the device settings. does this meet the goal?': (
        'User settings and Device settings in the Microsoft Entra admin center control options such as who can join devices to Azure AD, how many devices a user can join, and whether users can register devices. They do not contain Windows Hello for Business PIN length settings. The PIN minimum length is configured in a Windows Hello for Business policy within Microsoft Intune (via an Identity protection device configuration profile). Modifying Entra admin center settings alone cannot change the PIN length requirement, so this solution does not meet the goal.'
    ),
    '- (exam topic 3) you have a microsoft 365 subscription that contains 100 devices enrolled in microsoft intune. you need to review the startup processes and how often each device restarts. what should you use?': (
        'Endpoint Analytics in Microsoft Intune provides detailed startup performance data for enrolled Windows devices, including startup scores, boot process times, and restart frequency. It is the purpose-built tool for reviewing how quickly devices start up and how often they restart. The Intune Data Warehouse exposes historical compliance and inventory data. Azure Monitor collects platform-level diagnostic logs. Device Management in the Intune admin center shows current device state rather than historical performance metrics.'
    ),
    '- (exam topic 3) your company standardizes on windows 10 enterprise for all users. some users purchase their own computer from a retail store. the computers run windows 10 pro. you need to recommend a solution to upgrade the computers to windows 10 enterprise, join the computers to azure ad, and install several microsoft store apps. the solution must meet the following requirements: • ensure that any applications installed by the users are retained. • minimize user intervention. what is the best recommendation to achieve the goal? more than one answer choice may achieve the goal. select the best answer.': (
        'Windows Autopilot with subscription activation upgrades Windows 10 Pro to Enterprise, joins the device to Azure AD, and deploys Microsoft Store apps through Intune — all while preserving existing user-installed applications because no reimaging occurs. The user simply signs in with their corporate credentials during the OOBE or after setup to trigger the upgrade and enrollment. MDT and WDS both reimage the device, destroying existing user applications. A provisioning package requires manual application and cannot fully automate app installation from the Store at scale.'
    ),
    '- (exam topic 3) you have a microsoft 365 e5 subscription that contains a user named user1 and uses microsoft intune suite. you use microsoft intune to manage devices. you have a device named device1 that is enrolled in intune. you need to ensure that user1 can use remote help from the intune admin center for device1. which three actions should you perform? each correct answer presents part of the solution. note: each correct selection is worth one point.': (
        'Three steps are required: (A) Deploy the Remote Help app to Device1 so the device can accept incoming Remote Help sessions — without the app installed, the session cannot be established. (B) Assign the Help Desk Operator role to User1 in Intune, which grants the RBAC permissions needed to initiate Remote Help sessions from the Intune admin center. (F) Assign the Remote Help add-on license to User1, because Remote Help is a separately licensed feature of Intune Suite that is not included in the base Microsoft 365 E5 license. The Intune Administrator role grants broader administrative rights than the principle of least privilege requires. Re-running device onboarding does not affect Remote Help capability.'
    ),
    '- (exam topic 3) note: this question is part of a series of questions that present the same scenario. each question in the series contains a unique solution that might meet the stated goals. some question sets might have more than one correct solution, while others might not have a correct solution. after you answer a question in this section, you will not be able to return to it. as a result, these questions will not appear in the review screen. your network contains an active directory domain. the domain contains a computer named computer1 that runs windows 8.1. computer1 has apps that are compatible with windows 10. you need to perform a windows 10 in-place upgrade on computer1. solution: you copy the windows 10 installation media to a microsoft deployment toolkit (mdt) deployment share. you create a task sequence, and then you run the mdt deployment wizard on computer1. does this meet the goal?': (
        'Running the MDT deployment wizard launches a task sequence that replaces the existing operating system rather than performing a true in-place upgrade. A genuine in-place upgrade requires running setup.exe from within the running Windows 8.1 environment so that the installation process can migrate existing applications, user profiles, and settings. The MDT wizard approach reimages the computer and does not preserve installed applications or user data, so this solution does not meet the goal.'
    ),
    '- (exam topic 4) your company has 200 computers that run windows 10. the computers are managed by using microsoft intune. currently, windows updates are downloaded without using delivery optimization. you need to configure the computers to use delivery optimization. what should you create in intune?': (
        'Delivery Optimization settings are configured through a device configuration profile in Microsoft Intune. The Delivery Optimization template in the profile allows administrators to set the download mode (such as HTTP blended with peering, Group, or Internet), bandwidth limits, and cache settings to control how updates and app content are distributed across the network. A compliance policy evaluates device health but does not configure delivery settings. An update ring controls update scheduling and deferral but does not configure Delivery Optimization mode. An app protection policy manages app data handling.'
    ),
    '- (exam topic 4) you have a microsoft 365 tenant that uses microsoft intune. you use the company portal app to access and install published apps to enrolled devices. from the microsoft intune admin center, you add a microsoft store app. which two app information types are visible in the company portal? note: each correct selection is worth one point.': (
        "When a Microsoft Store app is added to Intune and users view it in the Company Portal, the Privacy URL (A) is displayed as a link to the app's privacy statement — a required field for Store apps — and the Developer (C) field shows the name of the company or individual that published the app. The Information URL and Owner fields are used internally in Intune for administrative purposes and are not surfaced to end users in the Company Portal app details view."
    ),
    '- (exam topic 4) you have a microsoft 365 subscription that uses microsoft intune suite. you use microsoft intune to manage devices. you need to ensure that the startup performance of managed windows 11 devices is captured and available for review in the intune admin center. what should you configure?': (
        'An Intune data collection policy enables the collection of endpoint analytics data — including startup performance metrics such as boot times, sign-in times, and restart frequency — from managed Windows 11 devices and makes the data available in the Endpoint Analytics section of the Intune admin center. The Azure Monitor agent collects data for Azure Monitor and Log Analytics workspaces, not the Intune admin center. Compliance policies assess device health against defined rules. Conditional Access policies control resource access based on compliance signals.'
    ),
}

SKIPPED_RECORD_KEYS = {
    ("sk0-005_7.pdf.xml", 8),
    ("sk0-005_7.pdf.xml", 93),
    ("sk0-005_7.pdf.xml", 233),
    ("sk0-005_7.pdf.xml", 251),
    ("sk0-005_7.pdf.xml", 284),
    ("microsoft.lead2pass.md-102.practice.test.2026-apr-15.by.samuel.230q.vce.pdf.xml", 232),
}

MANUAL_RECORD_OVERRIDES: dict[tuple[str, int], dict[str, object]] = {
    (
        "sk0-005_0.pdf.xml",
        126,
    ): {
        "Explanation": "Correct the proxy server routing so internal destinations continue to use the interface toward the corporate firewall and the default route for internet-bound traffic uses the internet-facing firewall. Removing or correcting the bad route entry restores outbound access for users while preserving the intended separation between internal and external traffic.",
    },
    (
        "sk0-005_2.pdf.xml",
        14,
    ): {
        "Explanation": "Resolve the UPS alarms by redistributing the redundant power feeds so no PDU exceeds 9.6A and each dual-power device is split across PDU A and PDU B. Keep the mail relay in Rack 1 with corrected power assignments, move VM Host 1 and VM Host 2 to Rack 2, and assign their primary and failover feeds across opposite PDUs so both redundancy and load limits are maintained.",
    },
    (
        "sk0-005_7.pdf.xml",
        24,
    ): {
        "question": "A Linux server was recently updated. Now, the server stops during the boot process with a blank screen and a UEFI Shell prompt. Which of the following is the MOST likely cause of this issue?",
        "Explanation": "The most likely cause is a missing Linux boot file that interrupted the UEFI boot process. A UEFI Shell prompt usually appears when the firmware cannot find the expected boot loader or related boot files, so the system drops to the shell instead of continuing startup. That makes the missing Linux boot file the best answer. References: [UEFI Shell Guide]",
    },
    (
        "sk0-005_7.pdf.xml",
        42,
    ): {
        "question": "An administrator is configuring a server to communicate with a new storage array. To do so, the administrator enters the WWPN of the new array in the server's storage configuration. Which of the following technologies is the new connection using?",
        "options": [
            {"label": "A", "text": "iSCSI", "images": []},
            {"label": "B", "text": "eSATA", "images": []},
            {"label": "C", "text": "NFS", "images": []},
            {"label": "D", "text": "FCoE", "images": []},
        ],
        "answer": "D",
        "Explanation": "WWPN stands for World Wide Port Name, which is associated with Fibre Channel storage networking. Of the listed options, FCoE is the Fibre Channel based technology, so it is the best match. iSCSI uses IP networking, NFS is a file-sharing protocol, and eSATA is direct-attached storage rather than a storage-network fabric.",
    },
    (
        "sk0-005_8.pdf.xml",
        3,
    ): {
        "Explanation": "Resolve the UPS alarms by redistributing the redundant power feeds so no PDU exceeds 9.6A and each dual-power device is split across PDU A and PDU B. Keep the mail relay in Rack 1 with corrected power assignments, move VM Host 1 and VM Host 2 to Rack 2, and assign their primary and failover feeds across opposite PDUs so both redundancy and load limits are maintained.",
    },
    (
        "SK0-005_en.pdf.xml",
        96,
    ): {
        "Explanation": "Correct the proxy server routing so internal destinations continue to use the interface toward the corporate firewall and the default route for internet-bound traffic uses the internet-facing firewall. Removing or correcting the bad route entry restores outbound access for users while preserving the intended separation between internal and external traffic.",
    },
    (
        "SK0-005_en.pdf.xml",
        166,
    ): {
        "question": "The HIDS logs on a server indicate a significant number of unauthorized access attempts via USB devices at startup. Which of the following steps should a server administrator take to BEST secure the server without limiting functionality?",
        "options": [
            {"label": "A", "text": "Set a BIOS/UEFI password on the server.", "images": []},
            {"label": "B", "text": "Change the boot order on the server and restrict console access.", "images": []},
            {"label": "C", "text": "Configure the host OS to deny login attempts via USB.", "images": []},
            {"label": "D", "text": "Disable all the USB ports on the server.", "images": []},
        ],
        "answer": "B",
    },
    (
        "SK0-005_en.pdf.xml",
        331,
    ): {
        "question": "IDS alerts indicate abnormal traffic patterns are coming from a specific server in a data center that hosts sensitive data. Upon further investigation, the server administrator notices this server has been infected with a virus due to an exploit of a known vulnerability in its database software. Which of the following should the administrator perform after removing the virus to mitigate this issue from reoccurring and to maintain high availability? (Select three).",
        "options": [
            {"label": "A", "text": "Run a vulnerability scanner on the server.", "images": []},
            {"label": "B", "text": "Repartition the hard drive that houses the database.", "images": []},
            {"label": "C", "text": "Patch the vulnerability.", "images": []},
            {"label": "D", "text": "Enable a host firewall.", "images": []},
            {"label": "E", "text": "Reformat the OS on the server.", "images": []},
            {"label": "F", "text": "Update the antivirus software.", "images": []},
            {"label": "G", "text": "Remove the database software.", "images": []},
            {"label": "H", "text": "Air gap the server from the network.", "images": []},
        ],
        "answer": "ACF",
        "Explanation": "After the virus is removed, the administrator should run a vulnerability scanner to identify any remaining exposure, patch the database vulnerability that was exploited, and update the antivirus software so similar threats are detected and blocked in the future. Those three actions reduce the chance of recurrence while maintaining service availability. Repartitioning, reformatting the OS, removing the database software, or air-gapping the server would create unnecessary downtime or data loss, and a host firewall alone does not correct the exploited software weakness.",
    },
    (
        "sk0-005_7.pdf.xml",
        151,
    ): {
        "Explanation": "Encryption at rest is the best answer because it protects data stored on a device if that device is lost or stolen. The data remains unreadable without the proper decryption key or credentials. Encryption in transit protects data while it moves across a network, end-to-end encryption focuses on sender-to-recipient communications, and public key encryption is a cryptographic method rather than the specific protection model described here.",
    },
    (
        "sk0-005_7.pdf.xml",
        287,
    ): {
        "Explanation": "Kerberos depends on close time synchronization between systems. If the server clock differs from the LDAP or domain controller time by more than a few minutes, Kerberos ticket validation fails and authentication errors appear in the logs. That makes an out-of-sync system clock the most likely cause in this scenario.",
    },
}


def normalize_text(value: str) -> str:
    value = value.replace("\xa0", " ")
    value = value.replace("\r", " ").replace("\n", " ")
    value = re.sub(r"\s+", " ", value)
    return value.strip()


def tidy_text(value: str) -> str:
    value = normalize_text(value)
    replacements = {
        "it.References": "it. References",
        "leastamount": "least amount",
        "onedisk": "one disk",
        "limitthe": "limit the",
        "foreach": "for each",
        "requiredto": "required to",
        "clientsoftware": "client software",
        "thepingcommand": "the ping command",
        "thepingandipconfigcommands": "the ping and ipconfig commands",
        "Which of me following": "Which of the following",
        "When of the following": "Which of the following",
        "tog in": "log in",
        "tans": "fans",
        "lo be encrypted": "to be encrypted",
        "deartext": "cleartext",
        "i SCSI": "iSCSI",
        "e SATA": "eSATA",
        "Fco E": "FCoE",
    }
    for old, new in replacements.items():
        value = value.replace(old, new)

    value = re.sub(r"\s+([,.;:?!])", r"\1", value)
    value = re.sub(r"([a-z])([A-Z])", r"\1 \2", value)
    value = re.sub(r"\\\\\s+", r"\\\\", value)
    value = re.sub(r"\s+\\", r" \\", value)
    return normalize_text(value)


def normalize_answer(value: str) -> str:
    return "".join(character for character in value.upper() if character.isalpha())


def image_content_type(extension: str) -> str:
    normalized = extension.lower().lstrip(".")
    return {
        "jpg": "image/jpeg",
        "jpeg": "image/jpeg",
        "png": "image/png",
        "gif": "image/gif",
        "bmp": "image/bmp",
        "tif": "image/tiff",
        "tiff": "image/tiff",
        "webp": "image/webp",
    }.get(normalized, "application/octet-stream")


def dedupe_preserve_order(values: list[str]) -> list[str]:
    seen: set[str] = set()
    deduped: list[str] = []

    for value in values:
        candidate = value.strip()
        if not candidate:
            continue
        key = candidate.lower()
        if key in seen:
            continue
        seen.add(key)
        deduped.append(candidate)

    return deduped


def append_text_paragraph(body: ET.Element, text: str) -> None:
    paragraph = ET.SubElement(body, f"{{{W_NS}}}p")
    run = ET.SubElement(paragraph, f"{{{W_NS}}}r")
    text_node = ET.SubElement(run, f"{{{W_NS}}}t")
    if text[:1].isspace() or text[-1:].isspace():
        text_node.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
    text_node.text = text


def append_image_paragraph(body: ET.Element, relationship_id: str) -> None:
    paragraph = ET.SubElement(body, f"{{{W_NS}}}p")
    run = ET.SubElement(paragraph, f"{{{W_NS}}}r")
    drawing = ET.SubElement(run, f"{{{W_NS}}}drawing")
    ET.SubElement(drawing, f"{{{A_NS}}}blip", {R_EMBED: relationship_id})


def should_exclude_pdf_block(block: dict[str, object], page_height: float) -> bool:
    bbox = block.get("bbox")
    if not isinstance(bbox, tuple) or len(bbox) != 4:
        return False

    top = float(bbox[1])
    bottom = float(bbox[3])
    if top < PDF_HEADER_MARGIN:
        return True
    if bottom > page_height - PDF_FOOTER_MARGIN:
        return True
    return False


def append_pdf_block_text(body: ET.Element, block: dict[str, object]) -> None:
    lines = block.get("lines")
    if not isinstance(lines, list):
        return

    for line in lines:
        if not isinstance(line, dict):
            continue
        text = "".join(
            span.get("text", "")
            for span in line.get("spans", [])
            if isinstance(span, dict)
        )
        normalized = normalize_text(text)
        if normalized:
            append_text_paragraph(body, normalized)


def build_pdf_word_xml(pdf_path: Path, xml_path: Path) -> None:
    ET.register_namespace("pkg", PKG_NS)
    ET.register_namespace("w", W_NS)
    ET.register_namespace("a", A_NS)
    ET.register_namespace("r", R_NS)
    ET.register_namespace("rels", RELS_NS)

    root = ET.Element(f"{{{PKG_NS}}}package")
    document_part = ET.SubElement(
        root,
        f"{{{PKG_NS}}}part",
        {
            PKG_NAME: "/word/document.xml",
            PKG_CONTENT_TYPE: WORD_DOCUMENT_CONTENT_TYPE,
        },
    )
    xml_data = ET.SubElement(document_part, f"{{{PKG_NS}}}xmlData")
    document = ET.SubElement(xml_data, f"{{{W_NS}}}document")
    body = ET.SubElement(document, f"{{{W_NS}}}body")

    relationships: list[tuple[str, str]] = []
    binary_parts: list[tuple[str, str, bytes]] = []
    relationship_index = 1
    image_index = 1

    with fitz.open(pdf_path) as pdf_document:
        for page in pdf_document:
            page_height = float(page.rect.height)
            page_data = page.get_text("dict")
            blocks = page_data.get("blocks") if isinstance(page_data, dict) else []
            if not isinstance(blocks, list):
                continue

            for block in blocks:
                if not isinstance(block, dict) or should_exclude_pdf_block(block, page_height):
                    continue

                block_type = block.get("type")
                if block_type == 0:
                    append_pdf_block_text(body, block)
                    continue

                if block_type != 1:
                    continue

                image_bytes = block.get("image")
                extension = str(block.get("ext") or "png")
                if not isinstance(image_bytes, (bytes, bytearray)) or not image_bytes:
                    continue

                relationship_id = f"rId{relationship_index}"
                relationship_index += 1

                image_name = f"image{image_index}.{extension.lower()}"
                image_index += 1

                binary_parts.append(
                    (
                        f"/word/media/{image_name}",
                        image_content_type(extension),
                        bytes(image_bytes),
                    )
                )
                relationships.append((relationship_id, f"media/{image_name}"))
                append_image_paragraph(body, relationship_id)

    ET.SubElement(body, f"{{{W_NS}}}sectPr")

    if relationships:
        relationships_part = ET.SubElement(
            root,
            f"{{{PKG_NS}}}part",
            {
                PKG_NAME: "/word/_rels/document.xml.rels",
                PKG_CONTENT_TYPE: WORD_RELATIONSHIPS_CONTENT_TYPE,
            },
        )
        relationships_data = ET.SubElement(relationships_part, f"{{{PKG_NS}}}xmlData")
        relationships_root = ET.SubElement(relationships_data, f"{{{RELS_NS}}}Relationships")
        for relationship_id, target in relationships:
            ET.SubElement(
                relationships_root,
                f"{{{RELS_NS}}}Relationship",
                {
                    "Id": relationship_id,
                    "Type": WORD_IMAGE_RELATIONSHIP_TYPE,
                    "Target": target,
                },
            )

    for part_name, content_type, payload in binary_parts:
        binary_part = ET.SubElement(
            root,
            f"{{{PKG_NS}}}part",
            {
                PKG_NAME: part_name,
                PKG_CONTENT_TYPE: content_type,
            },
        )
        binary_data = ET.SubElement(binary_part, f"{{{PKG_NS}}}binaryData")
        binary_data.text = base64.b64encode(payload).decode("ascii")

    ET.ElementTree(root).write(xml_path, encoding="utf-8", xml_declaration=True)


def ensure_pdf_xml_source(source_path: Path) -> None:
    if source_path.is_file() or not source_path.name.lower().endswith(".pdf.xml"):
        return

    pdf_path = source_path.with_name(source_path.name[:-4])
    if not pdf_path.is_file():
        return

    build_pdf_word_xml(pdf_path, source_path)


def normalize_part_name(part_name: str, target: str) -> str:
    if target.startswith("/"):
        return target

    base = PurePosixPath(part_name).parent
    combined = base.joinpath(target)
    normalized_parts: list[str] = []
    for item in combined.parts:
        if item in ("", "/", "."):
            continue
        if item == "..":
            if normalized_parts:
                normalized_parts.pop()
            continue
        normalized_parts.append(item)
    return "/" + "/".join(normalized_parts)


class PackageAssets:
    def __init__(self, root: ET.Element, workspace: Path, source_path: Path) -> None:
        self.workspace = workspace
        self.source_path = source_path
        self.relationships = self._load_relationships(root)
        self.binary_parts = self._load_binary_parts(root)
        self.output_dir = workspace / "extracted_images" / self._source_key(source_path)
        self.output_dir.mkdir(parents=True, exist_ok=True)
        self.saved_assets: dict[str, str] = {}

    def _source_key(self, source_path: Path) -> str:
        return re.sub(r"[^a-zA-Z0-9._-]+", "_", source_path.stem)

    def _load_relationships(self, root: ET.Element) -> dict[str, str]:
        part = root.find("pkg:part[@pkg:name='/word/_rels/document.xml.rels']/pkg:xmlData", NS)
        if part is None or not len(part):
            return {}

        relationships_root = part[0]
        relationships: dict[str, str] = {}
        for relationship in relationships_root.findall("rels:Relationship", NS):
            relationship_id = relationship.attrib.get("Id")
            target = relationship.attrib.get("Target")
            if relationship_id and target:
                relationships[relationship_id] = normalize_part_name("/word/document.xml", target)
        return relationships

    def _load_binary_parts(self, root: ET.Element) -> dict[str, tuple[str, str]]:
        parts: dict[str, tuple[str, str]] = {}
        for part in root.findall("pkg:part", NS):
            name = part.attrib.get(PKG_NAME)
            content_type = part.attrib.get(PKG_CONTENT_TYPE, "")
            binary = part.find("pkg:binaryData", NS)
            if name and binary is not None and binary.text:
                parts[name] = (content_type, binary.text)
        return parts

    def extract_paragraph_images(self, paragraph: ET.Element) -> list[str]:
        images: list[str] = []
        for blip in paragraph.iterfind(".//a:blip", NS):
            relationship_id = blip.attrib.get(R_EMBED)
            if not relationship_id:
                continue
            target = self.relationships.get(relationship_id)
            if not target:
                continue
            saved_path = self._save_image(target)
            if saved_path:
                images.append(saved_path)
        return dedupe_preserve_order(images)

    def _save_image(self, part_name: str) -> str | None:
        if part_name in self.saved_assets:
            return self.saved_assets[part_name]

        payload = self.binary_parts.get(part_name)
        if payload is None:
            return None

        _, binary_text = payload
        binary_bytes = base64.b64decode(re.sub(r"\s+", "", binary_text))
        output_path = self.output_dir / PurePosixPath(part_name).name
        output_path.write_bytes(binary_bytes)
        relative_path = output_path.relative_to(self.workspace).as_posix()
        self.saved_assets[part_name] = relative_path
        return relative_path


def paragraph_payload(paragraph: ET.Element, assets: PackageAssets | None = None) -> ParagraphPayload:
    parts: list[str] = []
    has_drawing = False

    for element in paragraph.iter():
        if element.tag == f"{W_TAG}t":
            parts.append(element.text or "")
        elif element.tag == f"{W_TAG}tab":
            parts.append(" ")
        elif element.tag == f"{W_TAG}br":
            parts.append(" ")
        elif element.tag == f"{W_TAG}drawing":
            has_drawing = True

    text = normalize_text("".join(parts))
    images = assets.extract_paragraph_images(paragraph) if assets else []
    if not text and has_drawing and not images:
        text = "[IMAGE]"
    return {"text": text, "images": images}


def paragraph_text(paragraph: ET.Element) -> str:
    payload = paragraph_payload(paragraph)
    if payload["text"]:
        return payload["text"]
    if payload["images"]:
        return "[IMAGE]"
    return ""


def has_numbering(paragraph: ET.Element) -> bool:
    return paragraph.find("w:pPr/w:numPr", NS) is not None


def question_record(question_id: int, source_name: str) -> QuestionDraft:
    return {
        "source": source_name,
        "questionID": question_id,
        "question_lines": [],
        "question_images": [],
        "options": [],
        "answer": "",
        "explanation_lines": [],
        "explanation_images": [],
    }


def add_option(record: QuestionDraft, text: str = "", images: list[str] | None = None) -> None:
    cleaned_text = tidy_text(text)
    option_images = dedupe_preserve_order(images or [])
    if not cleaned_text and not option_images:
        return
    record["options"].append({"text": cleaned_text, "images": option_images})


def is_promotional_record(record: QuestionRow) -> bool:
    question_text = str(record["question"]).lower()
    promotional_markers = [
        "thank you for trying our product",
        "powered by tcpdf",
        "practice exam features",
    ]
    return any(marker in question_text for marker in promotional_markers)


def parse_compact_inline_options(text: str) -> tuple[str, list[str]] | None:
    match = COMPACT_INLINE_OPTIONS_RE.match(text)
    if not match:
        return None

    option_block = normalize_text(match.group(2))
    option_matches = COMPACT_OPTION_PAIR_RE.findall(option_block)
    if len(option_matches) < 2:
        return None

    options = [normalize_text(option_text) for _, option_text in option_matches]
    return normalize_text(match.group(1)), options


def parse_answer_line(text: str) -> tuple[str, str] | None:
    compact_match = re.match(r"^(?:Correct\s+)?Answer(?:\(s\))?:\s*Explanation:\s*([A-Z][A-Z,\s]*)$", text, re.IGNORECASE)
    if compact_match:
        return normalize_answer(compact_match.group(1)), ""

    match = ANSWER_LINE_RE.match(text)
    if not match:
        return None

    answer = normalize_answer(match.group(1))
    explanation = normalize_text(match.group(2) or "")
    return answer, explanation


def split_answer_tail(text: str) -> tuple[str, str, str]:
    compact_match = re.search(r"(?:Correct\s+)?Answer(?:\(s\))?:\s*Explanation:\s*([A-Z][A-Z,\s]*)$", text, re.IGNORECASE)
    if compact_match:
        prefix = tidy_text(text[: compact_match.start()])
        answer = normalize_answer(compact_match.group(1))
        return prefix, answer, ""

    match = re.search(r"(?:Correct\s+)?Answer(?:\(s\))?:\s*([A-Z][A-Z,\s]*)(?:\s*Explanation:\s*(.*))?$", text, re.IGNORECASE)
    if not match:
        return tidy_text(text), "", ""

    prefix = tidy_text(text[: match.start()])
    answer = normalize_answer(match.group(1))
    explanation = tidy_text(match.group(2) or "")
    return prefix, answer, explanation


def is_reference_like(text: str) -> bool:
    normalized = tidy_text(text)
    if not normalized:
        return False
    if REFERENCE_MARKER_RE.search(normalized):
        return True
    if REFERENCE_LIKE_RE.search(normalized):
        return True
    return normalized.startswith("[") and normalized.endswith("]")


def split_reference_marker(text: str) -> tuple[str, str]:
    match = REFERENCE_MARKER_RE.search(text)
    if not match:
        return tidy_text(text), ""

    main_text = tidy_text(text[: match.start()])
    reference_text = tidy_text(text[match.end() :])
    return main_text, reference_text


def reorganize_reference_text(
    question_lines: list[str],
    explanation_lines: list[str],
) -> tuple[list[str], list[str]]:
    clean_question_lines: list[str] = []
    clean_explanation_lines: list[str] = []
    reference_lines: list[str] = []

    def collect(lines: list[str], destination: list[str]) -> None:
        collecting_references = False

        for raw_line in lines:
            line = tidy_text(raw_line)
            if not line:
                continue

            main_text, inline_reference = split_reference_marker(line)
            if inline_reference:
                if main_text:
                    destination.append(main_text)
                reference_lines.append(inline_reference)
                collecting_references = True
                continue

            if collecting_references and is_reference_like(line):
                reference_lines.append(line)
                continue

            if is_reference_like(line):
                reference_lines.append(line)
                collecting_references = True
                continue

            destination.append(line)

    collect(question_lines, clean_question_lines)
    collect(explanation_lines, clean_explanation_lines)

    clean_question_lines = dedupe_preserve_order(clean_question_lines)
    clean_explanation_lines = dedupe_preserve_order(clean_explanation_lines)
    reference_lines = dedupe_preserve_order(reference_lines)

    if reference_lines:
        clean_explanation_lines.append(f"References: {' '.join(reference_lines)}")

    return clean_question_lines, clean_explanation_lines


def canonical_question(text: str) -> str:
    base_text, _ = split_reference_marker(tidy_text(text))
    return re.sub(r"\s+", " ", base_text).strip().lower()


def finalize_record(record: QuestionDraft) -> QuestionRow:
    question_lines = [line for line in record["question_lines"] if line]
    explanation_lines = [line for line in record["explanation_lines"] if line]
    question_lines, explanation_lines = reorganize_reference_text(question_lines, explanation_lines)

    question_text = tidy_text(" ".join(question_lines))
    explanation_text = tidy_text(" ".join(explanation_lines))
    if not explanation_text:
        explanation_text = MANUAL_EXPLANATIONS.get(canonical_question(question_text), "")

    question_images = dedupe_preserve_order(record["question_images"])
    explanation_images = dedupe_preserve_order(record["explanation_images"])
    normalized_options: list[OptionRow] = []
    for index, option in enumerate(record["options"]):
        normalized_options.append(
            {
                "label": chr(ord("A") + index),
                "text": tidy_text(option["text"]),
                "images": dedupe_preserve_order(option["images"]),
            }
        )

    answer_text = normalize_answer(record["answer"])
    override = MANUAL_RECORD_OVERRIDES.get((record["source"], record["questionID"]))
    if override is not None:
        question_text = str(override.get("question", question_text))
        explanation_text = str(override.get("Explanation", explanation_text))
        answer_text = str(override.get("answer", answer_text))
        override_options = override.get("options")
        if isinstance(override_options, list):
            normalized_options = override_options

    return {
        "source": record["source"],
        "questionID": record["questionID"],
        "question": question_text,
        "questionImages": json.dumps(question_images, ensure_ascii=True),
        "options": json.dumps(normalized_options, ensure_ascii=True),
        "answer": answer_text,
        "Explanation": explanation_text,
        "explanationImages": json.dumps(explanation_images, ensure_ascii=True),
    }


def should_skip_record(record: QuestionRow) -> bool:
    return (record["source"], record["questionID"]) in SKIPPED_RECORD_KEYS


def extract_questions(source_path: Path) -> list[QuestionRow]:
    tree = ET.parse(source_path)
    root = tree.getroot()

    document_part = root.find("pkg:part[@pkg:name='/word/document.xml']/pkg:xmlData/w:document", NS)
    if document_part is None:
        raise ValueError("Could not locate /word/document.xml in the XML package.")

    body = document_part.find("w:body", NS)
    if body is None:
        raise ValueError("Could not locate the document body.")

    assets = PackageAssets(root, source_path.resolve().parent, source_path)
    paragraphs = list(body.iterfind(".//w:p", NS))

    records: list[QuestionRow] = []
    current: QuestionDraft | None = None
    mode = "idle"

    for paragraph in paragraphs:
        payload = paragraph_payload(paragraph, assets)
        text = payload["text"]
        images = payload["images"]
        if not text and not images:
            continue

        question_match = QUESTION_RE.match(text) if text else None
        if question_match:
            if current is not None:
                finalized = finalize_record(current)
                if not is_promotional_record(finalized) and not should_skip_record(finalized):
                    records.append(finalized)
            current = question_record(int(question_match.group(1)), source_path.name)
            mode = "question"
            continue

        if current is None:
            continue

        parsed_answer = parse_answer_line(text) if text else None
        if parsed_answer:
            answer, explanation_text = parsed_answer
            current["answer"] = answer
            if explanation_text:
                current["explanation_lines"].append(explanation_text)
            if images:
                current["explanation_images"].extend(images)
            mode = "after_answer"
            continue

        if text.startswith("Explanation:") if text else False:
            explanation_text = tidy_text(text.split(":", 1)[1])
            if explanation_text:
                current["explanation_lines"].append(explanation_text)
            if images:
                current["explanation_images"].extend(images)
            mode = "explanation"
            continue

        if mode == "question":
            squashed_option_match = SQUASHED_OPTION_RE.match(text) if text else None
            if squashed_option_match:
                add_option(current, squashed_option_match.group(2), images)
                continue

            short_labeled_option_match = SHORT_LABELED_OPTION_RE.match(text) if text else None
            if short_labeled_option_match:
                add_option(current, short_labeled_option_match.group(2), images)
                continue

            compact_inline_options = parse_compact_inline_options(text) if text else None
            if compact_inline_options and not has_numbering(paragraph):
                question_text, option_texts = compact_inline_options
                current["question_lines"].append(tidy_text(question_text))
                current["question_images"].extend(images)
                for option_text in option_texts:
                    add_option(current, option_text)
                continue

            inline_option_match = INLINE_OPTION_RE.match(text) if text else None
            if inline_option_match and not has_numbering(paragraph):
                current["question_lines"].append(tidy_text(inline_option_match.group(1)))
                current["question_images"].extend(images)
                add_option(current, inline_option_match.group(3))
                continue

            if has_numbering(paragraph):
                option_text, answer_text, explanation_text = split_answer_tail(text)
                if option_text and not QUESTION_NUMBER_ONLY_RE.match(option_text):
                    add_option(current, option_text, images)
                elif images:
                    add_option(current, "", images)
                if answer_text:
                    current["answer"] = answer_text
                    if explanation_text:
                        current["explanation_lines"].append(explanation_text)
                    mode = "after_answer"
                continue

            if text:
                current["question_lines"].append(tidy_text(text))
            if images:
                current["question_images"].extend(images)
            continue

        if text:
            current["explanation_lines"].append(tidy_text(text))
        if images:
            current["explanation_images"].extend(images)
        mode = "explanation"

    if current is not None:
        finalized = finalize_record(current)
        if not is_promotional_record(finalized) and not should_skip_record(finalized):
            records.append(finalized)

    return records


def merge_records(source_paths: list[Path]) -> tuple[list[QuestionRow], list[dict[str, object]]]:
    merged: list[QuestionRow] = []
    duplicates: list[dict[str, object]] = []
    seen_by_question: dict[str, QuestionRow] = {}

    for source_path in source_paths:
        for record in extract_questions(source_path):
            key = canonical_question(record["question"])
            if key in seen_by_question:
                existing = seen_by_question[key]
                duplicates.append(
                    {
                        "source": record["source"],
                        "questionID": record["questionID"],
                        "duplicateOfSource": existing["source"],
                        "duplicateOfQuestionID": existing["questionID"],
                        "question": record["question"],
                    }
                )
                continue

            seen_by_question[key] = record
            merged.append(record)

    return merged, duplicates


def write_csv(records: list[QuestionRow], destination: Path) -> None:
    with destination.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "question",
                "questionImages",
                "options",
                "answer",
                "Explanation",
                "explanationImages",
            ],
            extrasaction="ignore",
        )
        writer.writeheader()
        writer.writerows(records)


def write_duplicate_report(records: list[dict[str, object]], destination: Path) -> None:
    with destination.open("w", newline="", encoding="utf-8") as handle:
        writer = csv.DictWriter(
            handle,
            fieldnames=[
                "source",
                "questionID",
                "duplicateOfSource",
                "duplicateOfQuestionID",
                "question",
            ],
        )
        writer.writeheader()
        writer.writerows(records)


def sql_escape(value: str) -> str:
    return value.replace("'", "''")


def write_sql(records: list[QuestionRow], destination: Path) -> None:
    lines = [
        "BEGIN TRANSACTION;",
        "DROP TABLE IF EXISTS questions;",
        "CREATE TABLE questions (",
        "    id INTEGER PRIMARY KEY AUTOINCREMENT,",
        "    question TEXT NOT NULL,",
        "    question_images TEXT NOT NULL DEFAULT '[]',",
        "    options TEXT NOT NULL,",
        "    answer TEXT,",
        "    explanation TEXT,",
        "    explanation_images TEXT NOT NULL DEFAULT '[]'",
        ");",
    ]

    for record in records:
        lines.append(
            "INSERT INTO questions (question, question_images, options, answer, explanation, explanation_images) VALUES "
            f"('{sql_escape(record['question'])}', "
            f"'{sql_escape(record['questionImages'])}', "
            f"'{sql_escape(record['options'])}', "
            f"'{sql_escape(record['answer'])}', "
            f"'{sql_escape(record['Explanation'])}', "
            f"'{sql_escape(record['explanationImages'])}');"
        )

    lines.append("COMMIT;")
    destination.write_text("\n".join(lines) + "\n", encoding="utf-8")


def discover_source_files(workspace: Path) -> list[Path]:
    source_files = [workspace / file_name for file_name in DEFAULT_SOURCE_FILES]
    for path in source_files:
        ensure_pdf_xml_source(path)
    return [path for path in source_files if path.is_file()]


def main() -> None:
    workspace = Path(__file__).resolve().parent
    sources = discover_source_files(workspace)
    csv_output = workspace / "questions_sqlite.csv"
    sql_output = workspace / "questions_sqlite.sql"
    duplicate_output = workspace / "questions_duplicates.csv"

    records, duplicates = merge_records(sources)
    write_csv(records, csv_output)
    write_sql(records, sql_output)
    write_duplicate_report(duplicates, duplicate_output)

    missing_answers = sum(1 for record in records if not record["answer"])
    missing_explanations = sum(
        1 for record in records if not record["Explanation"] and not json.loads(record["explanationImages"])
    )
    question_images = sum(1 for record in records if json.loads(record["questionImages"]))
    explanation_images = sum(1 for record in records if json.loads(record["explanationImages"]))

    print(f"Sources: {', '.join(source.name for source in sources)}")
    print(f"Extracted {len(records)} records")
    print(f"Duplicates skipped: {len(duplicates)}")
    print(f"Rows missing answers: {missing_answers}")
    print(f"Rows missing explanations: {missing_explanations}")
    print(f"Rows with question images: {question_images}")
    print(f"Rows with explanation images: {explanation_images}")
    print(f"CSV: {csv_output}")
    print(f"SQL: {sql_output}")
    print(f"Duplicates: {duplicate_output}")


if __name__ == "__main__":
    main()