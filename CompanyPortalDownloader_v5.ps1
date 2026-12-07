#requires -Version 5.1
<#
.SYNOPSIS
    Download, install or update Microsoft Company Portal directly from Microsoft, with or without a WPF UI.
.DESCRIPTION
    Consolidates the supplied CompanyPortalDownloader, CompanyPortalReliableResolver,
    MSStoreEngine_ReliableCore and CompanyPortalAutoReliable scripts. Store SOAP
    request templates are retained from the supplied engine (original source credit:
    https://github.com/MattiasC85/Scripts/tree/master/OSD).

    Default: open the UI when no download mode or folder is specified.
    Specify -DownloadFolder (or -Download) to download silently. -UI overrides the
    folder-based mode. Installation occurs only with -Install or -Update (or a UI deployment selection). No scheduled task is created.

    Latest means the highest version of the unencrypted Company Portal package
    observed in the selected Microsoft Store channels, market, OS and architecture
    profiles. Store eligibility and historical availability can be staged. These
    service endpoints do not guarantee a globally latest package or a supported API.
    All channels can include prerelease builds. Use -Channel Retail for production.
    Unattended installation defaults to Retail and native architecture unless specified.
    Install and Update automatically include dependencies and register the app for
    the current Windows user, never SYSTEM or all users. No forced downgrade.

    A scan must complete without failed probes unless -AllowPartialScan is set.
    CDN URLs are resolved just before use. File digest and manifest identity/version
    are checked before a file is published to the download folder. This is not a
    separate Authenticode signature validation or an offline license download.
    Windows Appx deployment enforces package signing and applicable device policies.
    Required static PackageDependency entries are resolved recursively using the
    same Store metadata, with architecture, publisher and minimum version checks.
    If a required dependency is unavailable, the script fails instead of guessing.
    Dynamic runtime dependencies not declared in the manifest are not discovered.
    Package transfers use a streaming HttpClient by default, with optional Windows curl.exe.
    Both use the same validated temporary file, Microsoft CDN allowlist and retry path.
    The Store metadata scan is unchanged. Curl uses its own proxy configuration;
    HttpClient is preferred in environments using the Windows/.NET proxy settings.
.PARAMETER DownloadFolder
    Destination directory. Created if needed. Defaults to Desktop\CompanyPortalDownloads
    (or a profile/current-directory fallback if Desktop is unavailable).
.PARAMETER UI
    Open the WPF interface, also when a destination directory was provided.
.PARAMETER Download
    Download without the UI, using the default or specified folder.
.PARAMETER Channel
    All (download default), Retail (unattended install/update default), RP, WIS or WIF. All includes Insider channels.
.PARAMETER Architecture
    x64 (download default), x86, arm64, or All. All scans three device profiles and downloads
    one package, preferring a bundle when multiple packages have the same version.
    With dependencies, All resolves supported architectures present in that package.
    Installation requires the native Windows architecture; All is download-only.
.PARAMETER Version
    Latest or an exact four-part package version returned by the scan.
.PARAMETER Market
    Two-letter Store market. Defaults to NL.
.PARAMETER OSVersion
    Optional four-part Windows version used in Store device attributes. Otherwise
    the local Windows build and UBR are used.
.PARAMETER CheckOnly
    Scan and check for a locally verified matching package without downloading.
    With -IncludeDependencies also check the required dependency files.
    Exit 0 means the requested files exist, 10 means files are missing or invalid.
.PARAMETER IncludeDependencies
    Resolve required PackageDependency entries from the actual application manifest(s),
    including transitive framework dependencies. Save verified packages in Dependencies.
    This is automatically enabled by -Install and -Update.
.PARAMETER Install
    Download and register Company Portal for the current Windows user. Installs when
    absent, updates in place when older, and skips when equal or newer. Alias: InstallOrUpdate.
.PARAMETER Update
    Same as Install, but skip deployment if Company Portal is not already installed
    for the current user. Downloaded files are retained.
.PARAMETER ForceClose
    Allow Windows to close Company Portal if needed during deployment. Does not
    remove the app, force a downgrade or close all framework-dependent applications.
.PARAMETER Force
    Download again even if a matching verified file already exists.
.PARAMETER DownloadMethod
    HttpClient (default) or Curl. Applies to Company Portal and every dependency.
    HttpClient streams directly to disk with bounded reads and throttled progress.
    Curl uses Windows' built-in curl.exe; no third-party executable is required.
    This setting does not change the Store metadata scan.
.PARAMETER DownloadTimeoutSec
    Maximum duration per CDN transfer attempt (default 900 seconds). A stalled
    response/read is also bounded. Existing URL retries remain in effect.
.PARAMETER AllowPartialScan
    Allow selection from a partially failed scan. The result is explicitly marked
    incomplete; a newer package may exist in the failed probes.
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Downloads\CompanyPortal'
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -UI -DownloadFolder 'C:\Downloads\CompanyPortal'
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Downloads\CompanyPortal' -Channel Retail
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -CheckOnly -DownloadFolder 'C:\Downloads\CompanyPortal'
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Downloads\CompanyPortal' -IncludeDependencies
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Downloads\CompanyPortal' -Install
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -Update -ForceClose
.EXAMPLE
    .\CompanyPortalDownloader_v5.ps1 -DownloadFolder 'C:\Downloads\CompanyPortal' -IncludeDependencies -DownloadMethod Curl
.NOTES
    Intended for Windows PowerShell 5.1 or PowerShell 7 on Windows. The UI requires STA.
    The unattended path does not load WPF, WinGet, or the local Store COM service.
    Deployment uses the built-in Appx module (Windows PowerShell compatibility on PowerShell 7).
    Exit codes: 0 success, 1 failure, 10 check-only package missing.
#>
[CmdletBinding()]
param(
    [Alias('Destination','OutputFolder')][ValidateNotNullOrEmpty()][string]$DownloadFolder,
    [switch]$UI,
    [switch]$Download,
    [ValidateSet('x64','x86','arm64','All')][string]$Architecture = 'x64',
    [ValidateSet('All','Retail','RP','WIS','WIF')][string]$Channel = 'All',
    [ValidatePattern('^[A-Za-z]{2}$')][string]$Market = 'NL',
    [ValidatePattern('^(Latest|\d+\.\d+\.\d+\.\d+)$')][string]$Version = 'Latest',
    [ValidatePattern('^\d+\.\d+\.\d+\.\d+$')][string]$OSVersion,
    [switch]$CheckOnly,
    [switch]$IncludeDependencies,
    [Alias('InstallOrUpdate')][switch]$Install,
    [switch]$Update,
    [switch]$ForceClose,
    [switch]$Force,
    [switch]$AllowPartialScan,
    [ValidateSet('HttpClient','Curl')][string]$DownloadMethod = 'HttpClient',
    [ValidateRange(30,3600)][int]$DownloadTimeoutSec = 900,
    [Parameter(DontShow=$true)][ValidateSet('Scan','Download','Resolve')][string]$InternalAction,
    [Parameter(DontShow=$true)][object[]]$InternalRows,
    [Parameter(DontShow=$true)][object[]]$InternalDependencyRows
)

$ErrorActionPreference = 'Stop'
$script:SelfPath = $PSCommandPath
$script:ProductId = '9WZDNCRFJ3PZ'
$script:PackageName = 'Microsoft.CompanyPortal'
$script:PackageFamily = 'Microsoft.CompanyPortal_8wekyb3d8bbwe'
$script:Extensions = @('.appx','.appxbundle','.msix','.msixbundle')
$script:CookieURL = 'https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx'
$script:SoapHeaders = @{ 'Content-Type' = 'application/soap+xml; charset=utf-8' }
$script:Offsets = @(-60,-45,-30,-15,0,15,30,45,60)
$script:Locale = 'en-US'
$script:Sku = 48

# The SOAP bodies below are retained from MSStoreEngine_ReliableCore.ps1.
# Request timestamps and message IDs are substituted at runtime.

$script:CookieXML = @'
<Envelope xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance" xmlns:xsd="http://www.w3.org/2001/XMLSchema" xmlns="http://www.w3.org/2003/05/soap-envelope">
  <Header>
    <Action d3p1:mustUnderstand="1" xmlns:d3p1="http://www.w3.org/2003/05/soap-envelope" xmlns="http://www.w3.org/2005/08/addressing">http://www.microsoft.com/SoftwareDistribution/Server/ClientWebService/GetCookie</Action>
    <MessageID xmlns="http://www.w3.org/2005/08/addressing">urn:uuid:{MessageId}</MessageID>
    <To d3p1:mustUnderstand="1" xmlns:d3p1="http://www.w3.org/2003/05/soap-envelope" xmlns="http://www.w3.org/2005/08/addressing">https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx</To>
    <Security d3p1:mustUnderstand="1" xmlns:d3p1="http://www.w3.org/2003/05/soap-envelope" xmlns="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd">
      <Timestamp xmlns="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd">
        <Created>{Created}</Created>
        <Expires>{ExpiresCookie}</Expires>
      </Timestamp>
      <WindowsUpdateTicketsToken d4p1:id="ClientMSA" xmlns:d4p1="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd" xmlns="http://schemas.microsoft.com/msus/2014/10/WindowsUpdateAuthorization">
        <TicketType Name="MSA" Version="1.0" Policy="MBI_SSL">
          <User />
        </TicketType>
      </WindowsUpdateTicketsToken>
    </Security>
  </Header>
  <Body>
    <GetCookie xmlns="http://www.microsoft.com/SoftwareDistribution/Server/ClientWebService">
      <oldCookie></oldCookie>
      <lastChange>{LastChange}</lastChange>
      <currentTime>{CurrentTime}</currentTime>
      <protocolVersion>1.40</protocolVersion>
    </GetCookie>
  </Body>
</Envelope>
'@

$script:WUIDReqXML = @'
    <s:Envelope
	xmlns:a="http://www.w3.org/2005/08/addressing"
	xmlns:s="http://www.w3.org/2003/05/soap-envelope">
	<s:Header>
		<a:Action s:mustUnderstand="1">http://www.microsoft.com/SoftwareDistribution/Server/ClientWebService/SyncUpdates</a:Action>
		<a:MessageID>urn:uuid:{MessageId}</a:MessageID>
		<a:To s:mustUnderstand="1">https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx</a:To>
		<o:Security s:mustUnderstand="1"
			xmlns:o="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd">
			<Timestamp
				xmlns="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd">
				<Created>{Created}</Created>
				<Expires>{ExpiresSync}</Expires>
			</Timestamp>
			<wuws:WindowsUpdateTicketsToken wsu:id="ClientMSA"
				xmlns:wsu="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd"
				xmlns:wuws="http://schemas.microsoft.com/msus/2014/10/WindowsUpdateAuthorization">
				<TicketType Name="MSA" Version="1.0" Policy="MBI_SSL">
					{ReleaseType}
				</TicketType>
			</wuws:WindowsUpdateTicketsToken>
		</o:Security>
	</s:Header>
	<s:Body>
		<SyncUpdates
			xmlns="http://www.microsoft.com/SoftwareDistribution/Server/ClientWebService">
			<cookie>
				<Expiration>2045-03-11T02:02:48Z</Expiration>
				<EncryptedData>{CookieValue}</EncryptedData>
			</cookie>
			<parameters>
				<ExpressQuery>false</ExpressQuery>
				<InstalledNonLeafUpdateIDs>
					<int>1</int>
					<int>2</int>
					<int>3</int>
					<int>11</int>
					<int>19</int>
					<int>544</int>
					<int>549</int>
					<int>2359974</int>
					<int>2359977</int>
					<int>5169044</int>
					<int>8788830</int>
					<int>23110993</int>
					<int>23110994</int>
					<int>54341900</int>
					<int>54343656</int>
					<int>59830006</int>
					<int>59830007</int>
					<int>59830008</int>
					<int>60484010</int>
					<int>62450018</int>
					<int>62450019</int>
					<int>62450020</int>
					<int>66027979</int>
					<int>66053150</int>
					<int>97657898</int>
					<int>98822896</int>
					<int>98959022</int>
					<int>98959023</int>
					<int>98959024</int>
					<int>98959025</int>
					<int>98959026</int>
					<int>104433538</int>
					<int>104900364</int>
					<int>105489019</int>
					<int>117765322</int>
					<int>129905029</int>
					<int>130040031</int>
					<int>132387090</int>
					<int>132393049</int>
					<int>133399034</int>
					<int>138537048</int>
					<int>140377312</int>
					<int>143747671</int>
					<int>158941041</int>
					<int>158941042</int>
					<int>158941043</int>
					<int>158941044</int>
					<int>159123858</int>
					<int>159130928</int>
					<int>164836897</int>
					<int>164847386</int>
					<int>164848327</int>
					<int>164852241</int>
					<int>164852246</int>
					<int>164852252</int>
					<int>164852253</int>
				</InstalledNonLeafUpdateIDs>
				<OtherCachedUpdateIDs>
					<int>10</int>
					<int>17</int>
					<int>2359977</int>
					<int>5143990</int>
					<int>5169043</int>
					<int>5169047</int>
					<int>8806526</int>
					<int>9125350</int>
					<int>9154769</int>
					<int>10809856</int>
					<int>23110995</int>
					<int>23110996</int>
					<int>23110999</int>
					<int>23111000</int>
					<int>23111001</int>
					<int>23111002</int>
					<int>23111003</int>
					<int>23111004</int>
					<int>24513870</int>
					<int>28880263</int>
					<int>30077688</int>
					<int>30486944</int>
					<int>30526991</int>
					<int>30528442</int>
					<int>30530496</int>
					<int>30530501</int>
					<int>30530504</int>
					<int>30530962</int>
					<int>30535326</int>
					<int>30536242</int>
					<int>30539913</int>
					<int>30545142</int>
					<int>30545145</int>
					<int>30545488</int>
					<int>30546212</int>
					<int>30547779</int>
					<int>30548797</int>
					<int>30548860</int>
					<int>30549262</int>
					<int>30551160</int>
					<int>30551161</int>
					<int>30551164</int>
					<int>30553016</int>
					<int>30553744</int>
					<int>30554014</int>
					<int>30559008</int>
					<int>30559011</int>
					<int>30560006</int>
					<int>30560011</int>
					<int>30561006</int>
					<int>30563261</int>
					<int>30565215</int>
					<int>30578059</int>
					<int>30664998</int>
					<int>30677904</int>
					<int>30681618</int>
					<int>30682195</int>
					<int>30685055</int>
					<int>30702579</int>
					<int>30708772</int>
					<int>30709591</int>
					<int>30711304</int>
					<int>30715418</int>
					<int>30720106</int>
					<int>30720273</int>
					<int>30732075</int>
					<int>30866952</int>
					<int>30866964</int>
					<int>30870749</int>
					<int>30877852</int>
					<int>30878437</int>
					<int>30890151</int>
					<int>30892149</int>
					<int>30990917</int>
					<int>31049444</int>
					<int>31190936</int>
					<int>31196961</int>
					<int>31197811</int>
					<int>31198836</int>
					<int>31202713</int>
					<int>31203522</int>
					<int>31205442</int>
					<int>31205557</int>
					<int>31207585</int>
					<int>31208440</int>
					<int>31208451</int>
					<int>31209591</int>
					<int>31210536</int>
					<int>31211625</int>
					<int>31212713</int>
					<int>31213588</int>
					<int>31218518</int>
					<int>31219420</int>
					<int>31220279</int>
					<int>31220302</int>
					<int>31222086</int>
					<int>31227080</int>
					<int>31229030</int>
					<int>31238236</int>
					<int>31254198</int>
					<int>31258008</int>
					<int>36436779</int>
					<int>36437850</int>
					<int>36464012</int>
					<int>41916569</int>
					<int>47249982</int>
					<int>47283134</int>
					<int>58577027</int>
					<int>58578040</int>
					<int>58578041</int>
					<int>58628920</int>
					<int>59107045</int>
					<int>59125697</int>
					<int>59142249</int>
					<int>60466586</int>
					<int>60478936</int>
					<int>66450441</int>
					<int>66467021</int>
					<int>66479051</int>
					<int>75202978</int>
					<int>77436021</int>
					<int>77449129</int>
					<int>85159569</int>
					<int>90199702</int>
					<int>90212090</int>
					<int>96911147</int>
					<int>97110308</int>
					<int>98528428</int>
					<int>98665206</int>
					<int>98837995</int>
					<int>98842922</int>
					<int>98842977</int>
					<int>98846632</int>
					<int>98866485</int>
					<int>98874250</int>
					<int>98879075</int>
					<int>98904649</int>
					<int>98918872</int>
					<int>98945691</int>
					<int>98959458</int>
					<int>98984707</int>
					<int>100220125</int>
					<int>100238731</int>
					<int>100662329</int>
					<int>100795834</int>
					<int>100862457</int>
					<int>103124811</int>
					<int>103348671</int>
					<int>104369981</int>
					<int>104372472</int>
					<int>104385324</int>
					<int>104465831</int>
					<int>104465834</int>
					<int>104467697</int>
					<int>104473368</int>
					<int>104482267</int>
					<int>104505005</int>
					<int>104523840</int>
					<int>104550085</int>
					<int>104558084</int>
					<int>104659441</int>
					<int>104659675</int>
					<int>104664678</int>
					<int>104668274</int>
					<int>104671092</int>
					<int>104673242</int>
					<int>104674239</int>
					<int>104679268</int>
					<int>104686047</int>
					<int>104698649</int>
					<int>104751469</int>
					<int>104752478</int>
					<int>104755145</int>
					<int>104761158</int>
					<int>104762266</int>
					<int>104786484</int>
					<int>104853747</int>
					<int>104873258</int>
					<int>104983051</int>
					<int>105063056</int>
					<int>105116588</int>
					<int>105178523</int>
					<int>105318602</int>
					<int>105362613</int>
					<int>105364552</int>
					<int>105368563</int>
					<int>105369591</int>
					<int>105370746</int>
					<int>105373503</int>
					<int>105373615</int>
					<int>105376634</int>
					<int>105377546</int>
					<int>105378752</int>
					<int>105379574</int>
					<int>105381626</int>
					<int>105382587</int>
					<int>105425313</int>
					<int>105495146</int>
					<int>105862607</int>
					<int>105939029</int>
					<int>105995585</int>
					<int>106017178</int>
					<int>106129726</int>
					<int>106768485</int>
					<int>107825194</int>
					<int>111906429</int>
					<int>115121473</int>
					<int>115578654</int>
					<int>116630363</int>
					<int>117835105</int>
					<int>117850671</int>
					<int>118638500</int>
					<int>118662027</int>
					<int>118872681</int>
					<int>118873829</int>
					<int>118879289</int>
					<int>118889092</int>
					<int>119501720</int>
					<int>119551648</int>
					<int>119569538</int>
					<int>119640702</int>
					<int>119667998</int>
					<int>119674103</int>
					<int>119697201</int>
					<int>119706266</int>
					<int>119744627</int>
					<int>119773746</int>
					<int>120072697</int>
					<int>120144309</int>
					<int>120214154</int>
					<int>120357027</int>
					<int>120392612</int>
					<int>120399120</int>
					<int>120553945</int>
					<int>120783545</int>
					<int>120797092</int>
					<int>120881676</int>
					<int>120889689</int>
					<int>120999554</int>
					<int>121168608</int>
					<int>121268830</int>
					<int>121341838</int>
					<int>121729951</int>
					<int>121803677</int>
					<int>122165810</int>
					<int>125408034</int>
					<int>127293130</int>
					<int>127566683</int>
					<int>127762067</int>
					<int>127861893</int>
					<int>128571722</int>
					<int>128647535</int>
					<int>128698922</int>
					<int>128701748</int>
					<int>128771507</int>
					<int>129037212</int>
					<int>129079800</int>
					<int>129175415</int>
					<int>129317272</int>
					<int>129319665</int>
					<int>129365668</int>
					<int>129378095</int>
					<int>129424803</int>
					<int>129590730</int>
					<int>129603714</int>
					<int>129625954</int>
					<int>129692391</int>
					<int>129714980</int>
					<int>129721097</int>
					<int>129886397</int>
					<int>129968371</int>
					<int>129972243</int>
					<int>130009862</int>
					<int>130033651</int>
					<int>130040030</int>
					<int>130040032</int>
					<int>130040033</int>
					<int>130091954</int>
					<int>130100640</int>
					<int>130131267</int>
					<int>130131921</int>
					<int>130144837</int>
					<int>130171030</int>
					<int>130172071</int>
					<int>130197218</int>
					<int>130212435</int>
					<int>130291076</int>
					<int>130402427</int>
					<int>130405166</int>
					<int>130676169</int>
					<int>130698471</int>
					<int>130713390</int>
					<int>130785217</int>
					<int>131396908</int>
					<int>131455115</int>
					<int>131682095</int>
					<int>131689473</int>
					<int>131701956</int>
					<int>132142800</int>
					<int>132525441</int>
					<int>132765492</int>
					<int>132801275</int>
					<int>133399034</int>
					<int>134522926</int>
					<int>134524022</int>
					<int>134528994</int>
					<int>134532942</int>
					<int>134536993</int>
					<int>134538001</int>
					<int>134547533</int>
					<int>134549216</int>
					<int>134549317</int>
					<int>134550159</int>
					<int>134550214</int>
					<int>134550232</int>
					<int>134551154</int>
					<int>134551207</int>
					<int>134551390</int>
					<int>134553171</int>
					<int>134553237</int>
					<int>134554199</int>
					<int>134554227</int>
					<int>134555229</int>
					<int>134555240</int>
					<int>134556118</int>
					<int>134557078</int>
					<int>134560099</int>
					<int>134560287</int>
					<int>134562084</int>
					<int>134562180</int>
					<int>134563287</int>
					<int>134565083</int>
					<int>134566130</int>
					<int>134568111</int>
					<int>134624737</int>
					<int>134666461</int>
					<int>134672998</int>
					<int>134684008</int>
					<int>134916523</int>
					<int>135100527</int>
					<int>135219410</int>
					<int>135222083</int>
					<int>135306997</int>
					<int>135463054</int>
					<int>135779456</int>
					<int>135812968</int>
					<int>136097030</int>
					<int>136131333</int>
					<int>136146907</int>
					<int>136157556</int>
					<int>136320962</int>
					<int>136450641</int>
					<int>136466000</int>
					<int>136745792</int>
					<int>136761546</int>
					<int>136840245</int>
					<int>138160034</int>
					<int>138181244</int>
					<int>138210071</int>
					<int>138210107</int>
					<int>138232200</int>
					<int>138237088</int>
					<int>138277547</int>
					<int>138287133</int>
					<int>138306991</int>
					<int>138324625</int>
					<int>138341916</int>
					<int>138372035</int>
					<int>138372036</int>
					<int>138375118</int>
					<int>138378071</int>
					<int>138380128</int>
					<int>138380194</int>
					<int>138534411</int>
					<int>138618294</int>
					<int>138931764</int>
					<int>139536037</int>
					<int>139536038</int>
					<int>139536039</int>
					<int>139536040</int>
					<int>140367832</int>
					<int>140406050</int>
					<int>140421668</int>
					<int>140422973</int>
					<int>140423713</int>
					<int>140436348</int>
					<int>140483470</int>
					<int>140615715</int>
					<int>140802803</int>
					<int>140896470</int>
					<int>141189437</int>
					<int>141192744</int>
					<int>141382548</int>
					<int>141461680</int>
					<int>141624996</int>
					<int>141627135</int>
					<int>141659139</int>
					<int>141872038</int>
					<int>141993721</int>
					<int>142006413</int>
					<int>142045136</int>
					<int>142095667</int>
					<int>142227273</int>
					<int>142250480</int>
					<int>142518788</int>
					<int>142544931</int>
					<int>142546314</int>
					<int>142555433</int>
					<int>142653044</int>
					<int>143191852</int>
					<int>143258496</int>
					<int>143299722</int>
					<int>143331253</int>
					<int>143432462</int>
					<int>143632431</int>
					<int>143695326</int>
					<int>144219522</int>
					<int>144590916</int>
					<int>145410436</int>
					<int>146720405</int>
					<int>150810438</int>
					<int>151258773</int>
					<int>151315554</int>
					<int>151400090</int>
					<int>151429441</int>
					<int>151439617</int>
					<int>151453617</int>
					<int>151466296</int>
					<int>151511132</int>
					<int>151636561</int>
					<int>151823192</int>
					<int>151827116</int>
					<int>151850642</int>
					<int>152016572</int>
					<int>153111675</int>
					<int>153114652</int>
					<int>153123147</int>
					<int>153267108</int>
					<int>153389799</int>
					<int>153395366</int>
					<int>153718608</int>
					<int>154171028</int>
					<int>154315227</int>
					<int>154559688</int>
					<int>154978771</int>
					<int>154979742</int>
					<int>154985773</int>
					<int>154989370</int>
					<int>155044852</int>
					<int>155065458</int>
					<int>155578573</int>
					<int>156403304</int>
					<int>159085959</int>
					<int>159776047</int>
					<int>159816630</int>
					<int>160733048</int>
					<int>160733049</int>
					<int>160733050</int>
					<int>160733051</int>
					<int>160733056</int>
					<int>164824922</int>
					<int>164824924</int>
					<int>164824926</int>
					<int>164824930</int>
					<int>164831646</int>
					<int>164831647</int>
					<int>164831648</int>
					<int>164831650</int>
					<int>164835050</int>
					<int>164835051</int>
					<int>164835052</int>
					<int>164835056</int>
					<int>164835057</int>
					<int>164835059</int>
					<int>164836898</int>
					<int>164836899</int>
					<int>164836900</int>
					<int>164845333</int>
					<int>164845334</int>
					<int>164845336</int>
					<int>164845337</int>
					<int>164845341</int>
					<int>164845342</int>
					<int>164845345</int>
					<int>164845346</int>
					<int>164845349</int>
					<int>164845350</int>
					<int>164845353</int>
					<int>164845355</int>
					<int>164845358</int>
					<int>164845361</int>
					<int>164845364</int>
					<int>164847387</int>
					<int>164847388</int>
					<int>164847389</int>
					<int>164847390</int>
					<int>164848328</int>
					<int>164848329</int>
					<int>164848330</int>
					<int>164849448</int>
					<int>164849449</int>
					<int>164849451</int>
					<int>164849452</int>
					<int>164849454</int>
					<int>164849455</int>
					<int>164849457</int>
					<int>164849461</int>
					<int>164850219</int>
					<int>164850220</int>
					<int>164850222</int>
					<int>164850223</int>
					<int>164850224</int>
					<int>164850226</int>
					<int>164850227</int>
					<int>164850228</int>
					<int>164850229</int>
					<int>164850231</int>
					<int>164850236</int>
					<int>164850237</int>
					<int>164850240</int>
					<int>164850242</int>
					<int>164850243</int>
					<int>164852242</int>
					<int>164852243</int>
					<int>164852244</int>
					<int>164852247</int>
					<int>164852248</int>
					<int>164852249</int>
					<int>164852250</int>
					<int>164852251</int>
					<int>164852254</int>
					<int>164852256</int>
					<int>164852257</int>
					<int>164852258</int>
					<int>164852259</int>
					<int>164852260</int>
					<int>164852261</int>
					<int>164852262</int>
					<int>164853061</int>
					<int>164853063</int>
					<int>164853071</int>
					<int>164853072</int>
					<int>164853075</int>
					<int>168118980</int>
					<int>168118981</int>
					<int>168118983</int>
					<int>168118984</int>
					<int>168180375</int>
					<int>168180376</int>
					<int>168180378</int>
					<int>168180379</int>
					<int>168270830</int>
					<int>168270831</int>
					<int>168270833</int>
					<int>168270834</int>
					<int>168270835</int>
				</OtherCachedUpdateIDs>
				<SkipSoftwareSync>false</SkipSoftwareSync>
				<NeedTwoGroupOutOfScopeUpdates>true</NeedTwoGroupOutOfScopeUpdates>
				<FilterAppCategoryIds>
					<CategoryIdentifier>
						<Id>{WuCategoryId}</Id>
					</CategoryIdentifier>
				</FilterAppCategoryIds>
				<TreatAppCategoryIdsAsInstalled>true</TreatAppCategoryIdsAsInstalled>
				<AlsoPerformRegularSync>false</AlsoPerformRegularSync>
				<ComputerSpec/>
				<ExtendedUpdateInfoParameters>
					<XmlUpdateFragmentTypes>
						<XmlUpdateFragmentType>Extended</XmlUpdateFragmentType>
					</XmlUpdateFragmentTypes>
					<Locales>
						<string>en-US</string>
						<string>en</string>
					</Locales>
				</ExtendedUpdateInfoParameters>
				<ClientPreferredLanguages>
					<string>en-US</string>
				</ClientPreferredLanguages>
				<ProductsParameters>
					<SyncCurrentVersionOnly>false</SyncCurrentVersionOnly>
					<DeviceAttributes>{DeviceAttributes}</DeviceAttributes>
					<CallerAttributes>Interactive=1;IsSeeker=0;</CallerAttributes>
					<Products/>
				</ProductsParameters>
			</parameters>
		</SyncUpdates>
	</s:Body>
</s:Envelope>

'@

$script:FE3ReqXML = @'
<s:Envelope xmlns:a="http://www.w3.org/2005/08/addressing" xmlns:s="http://www.w3.org/2003/05/soap-envelope">
    <s:Header>
        <a:Action s:mustUnderstand="1">http://www.microsoft.com/SoftwareDistribution/Server/ClientWebService/GetExtendedUpdateInfo2</a:Action>
        <a:MessageID>urn:uuid:{MessageId}</a:MessageID>
        <a:To s:mustUnderstand="1">https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx/secured</a:To>
        <o:Security s:mustUnderstand="1" xmlns:o="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-secext-1.0.xsd">
            <Timestamp xmlns="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd">
                <Created>{Created}</Created>
                <Expires>{ExpiresSync}</Expires>
            </Timestamp>
            <wuws:WindowsUpdateTicketsToken wsu:id="ClientMSA" xmlns:wsu="http://docs.oasis-open.org/wss/2004/01/oasis-200401-wss-wssecurity-utility-1.0.xsd" xmlns:wuws="http://schemas.microsoft.com/msus/2014/10/WindowsUpdateAuthorization">
                <TicketType Name="MSA" Version="1.0" Policy="MBI_SSL">
                    {ReleaseType}
                </TicketType>
            </wuws:WindowsUpdateTicketsToken>
        </o:Security>
    </s:Header>
    <s:Body>
        <GetExtendedUpdateInfo2 xmlns="http://www.microsoft.com/SoftwareDistribution/Server/ClientWebService">
            <updateIDs>
                <UpdateIdentity>
                    <UpdateID>{UpdateID}</UpdateID>
                    <RevisionNumber>{RevisionNumber}</RevisionNumber>
                </UpdateIdentity>
            </updateIDs>
            <infoTypes>
                <XmlUpdateFragmentType>FileUrl</XmlUpdateFragmentType>
                <XmlUpdateFragmentType>FileDecryption</XmlUpdateFragmentType>
            </infoTypes>
            <deviceAttributes>{DeviceAttributes}</deviceAttributes>
        </GetExtendedUpdateInfo2>
    </s:Body>
</s:Envelope>
'@


function Get-CPDefaultFolder {
    $base = [Environment]::GetFolderPath('Desktop')
    if (-not $base) { $base = [Environment]::GetFolderPath('UserProfile') }
    if (-not $base) { $base = (Get-Location).Path }
    Join-Path $base 'CompanyPortalDownloads'
}

function Get-CPFullPath([string]$Path) {
    if ([string]::IsNullOrWhiteSpace($Path)) { $Path = Get-CPDefaultFolder }
    $Path = [Environment]::ExpandEnvironmentVariables($Path)
    $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Get-CPOsVersion {
    if ($OSVersion) { return $OSVersion }
    try {
        $cv = Get-ItemProperty 'HKLM:\SOFTWARE\Microsoft\Windows NT\CurrentVersion' -ErrorAction Stop
        return "10.0.$($cv.CurrentBuildNumber).$($cv.UBR)"
    } catch { return [Environment]::OSVersion.Version.ToString() }
}

function Get-CPDeviceAttributes {
    param([string]$Profile,[string]$Ring,[string]$Build)
    $arch = switch ($Profile) { x64 { 'AMD64' }; x86 { 'X86' }; arm64 { 'ARM64' } }
    if ($Ring -eq 'Retail') {
        $branch = 'ge_release'; $flightBranch = ''; $enabled = 0; $extra = ''
    } else {
        $branch = 'rs_prerelease'; $flightBranch = 'external'; $enabled = 1; $extra = 'FlightContent=Branch;'
    }
    $locale = $script:Locale; $sku = $script:Sku
    "BranchReadinessLevel=CB;CurrentBranch=$branch;OEMModel=Virtual Machine;FlightRing=$Ring;AttrDataVer=21;SystemManufacturer=Microsoft Corporation;InstallLanguage=$locale;OSUILocale=$locale;InstallationType=Client;FlightingBranchName=$flightBranch;FirmwareVersion=Hyper-V UEFI Release v2.5;SystemProductName=Virtual Machine;OSSkuId=$sku;${extra}App=WU_STORE;OEMName_Uncleaned=Microsoft Corporation;AppVer=$Build;OSArchitecture=$arch;SystemSKU=None;UpdateManagementGroup=2;IsFlightingEnabled=$enabled;IsDeviceRetailDemo=0;TelemetryLevel=3;OSVersion=$Build;DeviceFamily=Windows.Desktop;"
}

function Expand-CPTemplate([string]$Template,[hashtable]$Values) {
    foreach ($key in $Values.Keys) {
        # Values are inserted as XML text, not markup.
        $escaped = [Security.SecurityElement]::Escape([string]$Values[$key])
        $Template = $Template.Replace(('{' + $key + '}'), [string]$escaped)
    }
    $Template.Replace('{MessageId}', [guid]::NewGuid().ToString())
}

function Invoke-CPRest {
    param([string]$Uri,[string]$Method = 'Get',[string]$Body,[int]$Attempts = 3)
    $p = @{ Uri=$Uri; Method=$Method; TimeoutSec=35; ErrorAction='Stop'; UseBasicParsing=$true }
    if ($Method -eq 'Post') { $p.Headers=$script:SoapHeaders; $p.Body=$Body }
    for ($i=1; $i -le $Attempts; $i++) {
        try {
            $response = Invoke-RestMethod @p
            if ($null -eq $response) { throw 'Empty response from Microsoft.' }
            return ,$response
        } catch {
            if ($i -eq $Attempts) { throw }
            Write-Verbose "Microsoft request failed (attempt $i of $Attempts): $($_.Exception.Message)"
            Start-Sleep -Seconds ([math]::Min(8,[math]::Pow(2,$i)))
        }
    }
}

function ConvertTo-CPXml($Response) {
    if ($Response -is [System.Xml.XmlDocument]) { $doc = $Response }
    elseif ($Response -is [System.Xml.XmlNode]) { [xml]$doc = $Response.OuterXml }
    else { [xml]$doc = [string]$Response }
    $fault = $doc.SelectSingleNode("//*[local-name()='Fault']")
    if ($fault) { throw ('Microsoft SOAP fault: ' + $fault.InnerText) }
    return ,$doc
}

function Get-CPStoreProduct([string]$StoreMarket) {
    $uri = "https://storeedgefd.dsx.mp.microsoft.com/v9.0/products/$($script:ProductId)?market=$StoreMarket&locale=$($script:Locale)&deviceFamily=Windows.Desktop"
    $product = Invoke-CPRest -Uri $uri
    $fulfillment = $null
    foreach ($sku in @($product.Payload.Skus)) {
        if (-not $sku.FulfillmentData) { continue }
        try {
            if ($sku.FulfillmentData -is [string]) { $data = $sku.FulfillmentData | ConvertFrom-Json }
            else { $data = $sku.FulfillmentData }
            if ($data.WuCategoryId -and $data.PackageFamilyName -eq $script:PackageFamily) { $fulfillment=$data; break }
            if ($data.WuCategoryId -and -not $data.PackageFamilyName -and -not $fulfillment) { $fulfillment=$data }
        } catch { Write-Verbose "Could not parse a Store SKU: $($_.Exception.Message)" }
    }
    if (-not $fulfillment) { throw 'Store catalog did not return Company Portal fulfillment data.' }
    if ($fulfillment.PackageFamilyName -and $fulfillment.PackageFamilyName -ne $script:PackageFamily) { throw 'Unexpected Store package family.' }
    if ([string]$fulfillment.WuCategoryId -notmatch '^[0-9a-fA-F-]{36}$') { throw 'Invalid Windows Update category ID.' }
    [pscustomobject]@{ ProductId=$script:ProductId; PackageFamilyName=$script:PackageFamily; WuCategoryId=[string]$fulfillment.WuCategoryId; ProductName=[string]$product.Payload.Title }
}

function Get-CPRevisionKey([System.Xml.XmlNode]$Node) {
    # The supplied engine links the Files and SecuredFragment records using the
    # internal numeric ID. Locate the nearest containing ID rather than relying
    # on an exact number of XML parent levels.
    $p=$Node.ParentNode
    while ($p -and $p.NodeType -eq [System.Xml.XmlNodeType]::Element) {
        $id=$p.SelectSingleNode("./*[local-name()='ID']")
        if ($id -and $id.InnerText -match '^\d+$') { return [string]$id.InnerText }
        $p=$p.ParentNode
    }
    return ''
}

function Get-CPUpdateIdentity([System.Xml.XmlNode]$Fragment) {
    $p=$Fragment.ParentNode
    while ($p -and $p.NodeType -eq [System.Xml.XmlNodeType]::Element) {
        $ident=$p.SelectSingleNode("./*[local-name()='UpdateIdentity']")
        if (-not $ident) {
            $ident=$p.SelectSingleNode("./*[@UpdateID and @RevisionNumber]")
        }
        if ($ident) {
            $id=[string]$ident.UpdateID; $rev=[string]$ident.RevisionNumber
            if ($id -match '^[0-9a-fA-F-]{36}$' -and $rev -match '^\d+$') {
                return [pscustomobject]@{UpdateID=$id;Revision=$rev}
            }
        }
        # Stop once we reach the revision's own container; do not take a sibling's identity.
        if ($p.SelectSingleNode("./*[local-name()='ID']")) {
            $all=@($p.SelectNodes(".//*[local-name()='UpdateIdentity' or (@UpdateID and @RevisionNumber)]"))
            $valid=@($all | Where-Object { [string]$_.UpdateID -match '^[0-9a-fA-F-]{36}$' -and [string]$_.RevisionNumber -match '^\d+$' })
            if ($valid.Count -eq 1) { return [pscustomobject]@{UpdateID=[string]$valid[0].UpdateID;Revision=[string]$valid[0].RevisionNumber} }
            break
        }
        $p=$p.ParentNode
    }
    return $null
}

function Get-CPDigestAlgorithm([string]$Digest) {
    try { $length=[Convert]::FromBase64String($Digest).Length } catch { return '' }
    switch ($length) { 20 { 'SHA1' }; 32 { 'SHA256' }; default { '' } }
}

function ConvertFrom-CPMetadata {
    param([System.Xml.XmlDocument]$Document,[string]$Profile,[string]$Ring,[int]$Offset,[string]$Build,[string]$TargetArchitecture,$Product)
    # Use the same XML unwrapping as the supplied resolver. SyncUpdates embeds
    # update XML as escaped markup. Accept already-unwrapped markup as well.
    if (-not $Document.SelectSingleNode("//*[local-name()='SyncUpdatesResult']")) { throw 'Unexpected SyncUpdates response (result missing).' }
    [xml]$expanded = $Document.InnerXml.Replace('&lt;','<').Replace('&gt;','>')
    $identities=@{}
    foreach ($fragment in @($expanded.SelectNodes("//*[local-name()='SecuredFragment']"))) {
        $key=Get-CPRevisionKey $fragment
        $identity=Get-CPUpdateIdentity $fragment
        if ($key -and $identity) { $identities[$key]=$identity }
    }
    foreach ($files in @($expanded.SelectNodes("//*[local-name()='Files']"))) {
        $key=Get-CPRevisionKey $files
        foreach ($file in @($files.SelectNodes("./*[local-name()='File']"))) {
            $rawName=[string]$file.GetAttribute('FileName')
            $identifier=[string]$file.GetAttribute('InstallerSpecificIdentifier')
            $name=if ($identifier) { "${identifier}_$rawName" } else { $rawName }
            # Keep framework candidates from the same Company Portal catalog scan.
            # Do not download any of them unless a verified manifest requires them.
            $ext=[IO.Path]::GetExtension($rawName).ToLowerInvariant()
            if ($ext -notin $script:Extensions) { continue }
            $pattern='(?i)(?:^|_)(?<n>[a-z0-9.-]{3,50})_(?<v>\d+\.\d+\.\d+\.\d+)_(?<a>x64|x86|arm64|arm|neutral)_'
            $match=[regex]::Match($identifier,$pattern)
            $sourceName=$identifier
            if (-not $match.Success) { $match=[regex]::Match($name,$pattern); $sourceName=$name }
            if (-not $match.Success) { continue }
            $packageName=$match.Groups['n'].Value; $ver=$match.Groups['v'].Value; $arch=$match.Groups['a'].Value.ToLowerInvariant()
            $isCP=($packageName -ieq $script:PackageName)
            if ($arch -notin @('x64','x86','arm64','neutral')) { continue }
            if ($isCP -and $TargetArchitecture -ne 'All' -and $arch -notin @($TargetArchitecture,'neutral')) { continue }
            $publisherId=''
            $tail=$sourceName.Substring($match.Index+$match.Length)
            $full=[regex]::Match($tail,'(?i)^(?<r>[^_]*)_(?<p>[a-z0-9]{13})(?=$|[_.])')
            if ($full.Success) {
                $publisherId=$full.Groups['p'].Value.ToLowerInvariant()
                if ($full.Groups['r'].Value -notin @('','~')) { continue }
            }
            if ($isCP -and $publisherId -and $publisherId -ne '8wekyb3d8bbwe') { continue }
            $digest=[string]$file.GetAttribute('Digest')
            $algorithm=Get-CPDigestAlgorithm $digest
            if (-not $algorithm -or -not $key -or -not $identities.ContainsKey($key)) {
                if ($isCP) { throw "Company Portal $ver has missing FileDigest or UpdateID/Revision metadata." }
                # Irrelevant incomplete dependency records must not fail the main scan.
                # A required dependency without a valid record fails at resolution.
                continue
            }
            $identity=$identities[$key]
            $size=0L; [void][long]::TryParse([string]$file.GetAttribute('Size'),[ref]$size)
            $family=if ($isCP) {$script:PackageFamily} elseif ($publisherId) {"${packageName}_$publisherId"} else {''}
            [pscustomobject]@{
                ProductId=$script:ProductId; ProductName=$Product.ProductName; PackageFamilyName=$family
                PackageName=$packageName; PublisherId=$publisherId; IsCompanyPortal=$isCP
                WuCategoryId=$Product.WuCategoryId; Version=$ver; Architecture=$arch; Extension=$ext
                FileName=$name; UpdateID=$identity.UpdateID; Revision=$identity.Revision
                Digest=$digest; DigestAlgorithm=$algorithm; MaxDownloadSize=$size
                OSVersion=$Build; Profile=$Profile; ReleaseChannel=$Ring; Offset=$Offset
            }
        }
    }
}

function Get-CPProbe {
    param($Product,[string]$Profile,[string]$Ring,[int]$Offset,[string]$Build,[string]$TargetArchitecture,[datetime]$Anchor)
    $attributes=Get-CPDeviceAttributes -Profile $Profile -Ring $Ring -Build $Build
    $lastChange=$Anchor.AddYears(-2).AddDays($Offset).ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ',[Globalization.CultureInfo]::InvariantCulture)
    $now=[datetime]::UtcNow
    $cookieBody=Expand-CPTemplate $script:CookieXML @{
        Created=$now.ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); ExpiresCookie=$now.AddDays(27).ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
        LastChange=$lastChange; CurrentTime=$now.AddMilliseconds(7).ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
    }
    $cookie=ConvertTo-CPXml (Invoke-CPRest -Uri $script:CookieURL -Method Post -Body $cookieBody)
    $encrypted=$cookie.SelectSingleNode("//*[local-name()='EncryptedData']")
    if (-not $encrypted -or -not $encrypted.InnerText) { throw 'GetCookie returned no EncryptedData.' }
    $now=[datetime]::UtcNow
    $syncBody=Expand-CPTemplate $script:WUIDReqXML @{
        CookieValue=$encrypted.InnerText; WuCategoryId=$Product.WuCategoryId; ReleaseType=$Ring
        Locale=$script:Locale; OSSkuId=$script:Sku; OSVersion=$Build; DeviceAttributes=$attributes
        Created=$now.ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); ExpiresSync=$now.AddMinutes(5).ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
    }
    $response=ConvertTo-CPXml (Invoke-CPRest -Uri $script:CookieURL -Method Post -Body $syncBody)
    ConvertFrom-CPMetadata -Document $response -Profile $Profile -Ring $Ring -Offset $Offset -Build $Build -TargetArchitecture $TargetArchitecture -Product $Product
}

function Sort-CPCandidates {
    param([object[]]$Candidates)
    $Candidates | Sort-Object -Property @(
        @{Expression={ [version]$_.Version };Descending=$true},
        @{Expression={ $_.Extension -in @('.appxbundle','.msixbundle') };Descending=$true},
        @{Expression={ $_.ReleaseChannel -split ',' -contains 'Retail' };Descending=$true},
        @{Expression={ $_.Architecture -eq 'x64' };Descending=$true},
        @{Expression={ $_.MaxDownloadSize };Descending=$true},
        @{Expression={ $_.FileName };Ascending=$true},
        @{Expression={ $_.UpdateID };Ascending=$true},
        @{Expression={ [int]$_.Revision };Descending=$true}
    )
}

function Invoke-CPScan {
    param([string]$TargetArchitecture,[string]$StoreMarket,[string]$StoreChannel,[string]$Build,[bool]$PartialAllowed=$false)
    $product=Get-CPStoreProduct $StoreMarket
    $rings=if ($StoreChannel -eq 'All') { @('Retail','RP','WIS','WIF') } else { @($StoreChannel) }
    $profiles=if ($TargetArchitecture -eq 'All') { @('x64','x86','arm64') } else { @($TargetArchitecture) }
    $observed=@{}; $failures=New-Object 'System.Collections.Generic.List[string]'
    $total=$script:Offsets.Count * @($rings).Count * @($profiles).Count
    $done=0; $anchor=[datetime]::UtcNow
    try {
        foreach ($profile in $profiles) {
            foreach ($offset in $script:Offsets) {
                foreach ($ring in $rings) {
                    $done++
                    $label="$profile / $ring / lastChange $offset days ($done of $total)"
                    Write-Progress -Activity 'Scanning Company Portal Store metadata' -Status $label -PercentComplete ([int](100*($done-1)/$total))
                    Write-Verbose $label
                    try {
                        $rows=@(Get-CPProbe -Product $product -Profile $profile -Ring $ring -Offset $offset -Build $Build -TargetArchitecture $TargetArchitecture -Anchor $anchor)
                        foreach ($row in $rows) {
                            $key='{0}|{1}|{2}|{3}|{4}' -f $row.UpdateID,$row.Revision,$row.Digest,$row.Architecture,$row.FileName
                            if (-not $observed.ContainsKey($key)) {
                                $observed[$key]=[pscustomobject]@{
                                    ProductId=$row.ProductId; ProductName=$row.ProductName; PackageFamilyName=$row.PackageFamilyName; WuCategoryId=$row.WuCategoryId
                                    PackageName=$row.PackageName; PublisherId=$row.PublisherId; IsCompanyPortal=$row.IsCompanyPortal
                                    Version=$row.Version; Architecture=$row.Architecture; Extension=$row.Extension; FileName=$row.FileName
                                    UpdateID=$row.UpdateID; Revision=$row.Revision; Digest=$row.Digest; DigestAlgorithm=$row.DigestAlgorithm
                                    MaxDownloadSize=$row.MaxDownloadSize; OSVersion=$row.OSVersion
                                    Origins=(New-Object 'System.Collections.Generic.List[object]'); ReleaseChannel=''; LastChangeOffsets=''; Profiles=''; Recommended=''
                                }
                            }
                            $entry=$observed[$key]
                            $entry.Origins.Add([pscustomobject]@{Profile=$profile;Channel=$ring;Offset=$offset})
                        }
                    } catch {
                        $msg="${label}: $($_.Exception.Message)"
                        $failures.Add($msg); Write-Verbose $msg
                    }
                }
            }
        }
    } finally { Write-Progress -Activity 'Scanning Company Portal Store metadata' -Completed }
    if ($failures.Count -eq $total) { throw "All $total Store probes failed. First error: $($failures[0])" }
    if ($failures.Count -gt 0 -and -not $PartialAllowed) {
        throw "$($failures.Count) of $total Store probes failed. No package selected because a newer build may have been missed. First error: $($failures[0]). Use -AllowPartialScan only if you accept an incomplete result."
    }
    $cpRows=@($observed.Values | Where-Object {$_.IsCompanyPortal})
    if ($cpRows.Count -eq 0) { throw 'No unencrypted Company Portal application package was found for the requested Store scope.' }
    if ($failures.Count -gt 0) { Write-Warning "Incomplete scan: $($failures.Count) of $total probes failed. Latest is not guaranteed within the requested scope." }
    foreach ($entry in $observed.Values) {
        $entry.ReleaseChannel=(@($entry.Origins | ForEach-Object {$_.Channel} | Sort-Object -Unique) -join ',')
        $entry.LastChangeOffsets=(@($entry.Origins | ForEach-Object {$_.Offset} | Sort-Object -Unique) -join ',')
        $entry.Profiles=(@($entry.Origins | ForEach-Object {$_.Profile} | Sort-Object -Unique) -join ',')
    }
    $sorted=@(Sort-CPCandidates -Candidates $cpRows)
    $frameworkRows=@($observed.Values | Where-Object {-not $_.IsCompanyPortal})
    $sorted[0].Recommended='Latest'
    [pscustomobject]@{
        Candidates=$sorted; DependencyCandidates=$frameworkRows; LatestVersion=$sorted[0].Version; ObservedVersions=@($sorted.Version | Select-Object -Unique)
        TotalProbes=$total; SuccessfulProbes=$total-$failures.Count; FailedProbes=$failures.Count
        IsComplete=($failures.Count -eq 0); Failures=@($failures.ToArray()); Architecture=$TargetArchitecture
        Channel=$StoreChannel; Market=$StoreMarket; OSVersion=$Build; ScannedAt=$anchor.ToString('o')
    }
}

function Select-CPTarget {
    param([object[]]$Candidates,[string]$RequestedVersion='Latest')
    $sorted=@(Sort-CPCandidates -Candidates $Candidates)
    if ($sorted.Count -eq 0) { throw 'No Company Portal candidates.' }
    $wanted=if ($RequestedVersion -eq 'Latest') { [version]$sorted[0].Version } else { [version]$RequestedVersion }
    $matches=@($sorted | Where-Object { [version]$_.Version -eq $wanted })
    if ($matches.Count -eq 0) { throw "Company Portal version $wanted was not found in this scan." }
    # Never silently fall back to an older version if its URL cannot be obtained.
    $matches
}

function Test-CPMicrosoftUrl([string]$Url) {
    try { $u=[uri]$Url } catch { return $false }
    if (-not $u.IsAbsoluteUri -or $u.Scheme -notin @('http','https') -or $u.UserInfo) { return $false }
    $h=$u.DnsSafeHost.ToLowerInvariant()
    return ($h -eq 'delivery.mp.microsoft.com' -or $h.EndsWith('.delivery.mp.microsoft.com') -or $h -eq 'download.windowsupdate.com' -or $h.EndsWith('.download.windowsupdate.com'))
}

function Get-CPFileLocations {
    param($Candidate)
    # Resolve at download time, not during the 36/108 probe scan. Short-lived
    # signed CDN URLs can expire before a large scan completes.
    $seen=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal); $errors=New-Object 'System.Collections.Generic.List[string]'
    # Keep one origin for each channel and profile.
    $origins=@($Candidate.Origins | Group-Object -Property Profile,Channel | ForEach-Object {$_.Group[0]} | Sort-Object -Property @{Expression={$_.Channel -eq 'Retail'};Descending=$true},Channel,Profile)
    foreach ($origin in $origins) {
        try {
            $now=[datetime]::UtcNow
            $body=Expand-CPTemplate $script:FE3ReqXML @{
                UpdateID=$Candidate.UpdateID; RevisionNumber=$Candidate.Revision; ReleaseType=$origin.Channel
                Locale=$script:Locale; OSSkuId=$script:Sku; OSVersion=$Candidate.OSVersion
                Created=$now.ToString('yyyy-MM-ddTHH:mm:ss.fffZ'); ExpiresSync=$now.AddMinutes(5).ToString('yyyy-MM-ddTHH:mm:ss.fffZ')
                DeviceAttributes=(Get-CPDeviceAttributes -Profile $origin.Profile -Ring $origin.Channel -Build $Candidate.OSVersion)
            }
            $doc=ConvertTo-CPXml (Invoke-CPRest -Uri ($script:CookieURL+'/secured') -Method Post -Body $body)
            foreach ($location in @($doc.SelectNodes("//*[local-name()='FileLocation']"))) {
                $dn=$location.SelectSingleNode("./*[local-name()='FileDigest']")
                $un=$location.SelectSingleNode("./*[local-name()='Url']")
                if (-not $dn -or -not $un) { continue }
                $digest=$dn.InnerText.Trim(); $url=$un.InnerText.Trim()
                if ($digest -cne $Candidate.Digest -or -not (Test-CPMicrosoftUrl $url)) { continue }
                [void]$seen.Add($url)
            }
        } catch {
            $errors.Add("$($origin.Profile)/$($origin.Channel): $($_.Exception.Message)")
        }
    }
    if ($seen.Count -eq 0) {
        $detail=if ($errors.Count) { ' First error: '+$errors[0] } else { '' }
        throw "No Microsoft CDN URL matched the expected package FileDigest for $($Candidate.Version) (UpdateID $($Candidate.UpdateID)).$detail"
    }
    # The original resolver preferred the TLU payload host; never accept an
    # unmatched FileLocation or block map merely because it has this host.
    $seen | Sort-Object -Property @{Expression={ $_ -match '^https://' };Descending=$true},@{Expression={ $_ -match '://tlu\.dl\.delivery\.mp\.microsoft\.com/' };Descending=$true}
}

function Get-CPFileDigest([string]$Path,[string]$Algorithm) {
    $hash=if ($Algorithm -eq 'SHA256') { [Security.Cryptography.SHA256]::Create() } else { [Security.Cryptography.SHA1]::Create() }
    $stream=[IO.File]::OpenRead($Path)
    try { [Convert]::ToBase64String($hash.ComputeHash($stream)) }
    finally { $stream.Dispose(); $hash.Dispose() }
}

function Get-CPPublisherId([string]$Publisher) {
    # Windows package family publisher ID: SHA256 of UTF-16LE publisher,
    # first 64 bits encoded in the Windows package base32 alphabet.
    $hash=[Security.Cryptography.SHA256]::Create()
    try { $bytes=$hash.ComputeHash([Text.Encoding]::Unicode.GetBytes($Publisher)) }
    finally { $hash.Dispose() }
    $bits=(($bytes[0..7] | ForEach-Object {[Convert]::ToString([int]$_,2).PadLeft(8,'0')}) -join '')+'0'
    $alphabet='0123456789abcdefghjkmnpqrstvwxyz'
    $chars=for ($i=0; $i -lt 65; $i+=5) { $alphabet[[Convert]::ToInt32($bits.Substring($i,5),2)] }
    $chars -join ''
}

function Read-CPZipXml($Entry) {
    if (-not $Entry -or $Entry.Length -gt 16777216) { throw 'Missing or oversized package manifest.' }
    $settings=New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing=[System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver=$null
    $settings.MaxCharactersInDocument=16777216
    $stream=$Entry.Open()
    try {
        $reader=[System.Xml.XmlReader]::Create($stream,$settings)
        try {
            $doc=New-Object System.Xml.XmlDocument
            $doc.XmlResolver=$null
            $doc.Load($reader)
            return ,$doc
        } finally { $reader.Dispose() }
    } finally { $stream.Dispose() }
}

function Get-CPManifestData([System.Xml.XmlDocument]$Xml) {
    $identity=$Xml.DocumentElement.SelectSingleNode("./*[local-name()='Identity']")
    if (-not $identity) { throw 'Package manifest Identity is missing.' }
    $name=$identity.GetAttribute('Name'); $publisher=$identity.GetAttribute('Publisher')
    $ver=$identity.GetAttribute('Version'); $arch=$identity.GetAttribute('ProcessorArchitecture').ToLowerInvariant()
    if (-not $arch) { $arch='neutral' }
    if ($name -notmatch '^[A-Za-z0-9.-]{3,50}$' -or -not $publisher -or $ver -notmatch '^\d+\.\d+\.\d+\.\d+$') { throw 'Invalid package manifest identity.' }
    $resourceNode=$Xml.DocumentElement.SelectSingleNode("./*[local-name()='Properties']/*[local-name()='ResourcePackage']")
    $frameworkNode=$Xml.DocumentElement.SelectSingleNode("./*[local-name()='Properties']/*[local-name()='Framework']")
    # ResourceId alone is not sufficient to classify a package: application
    # payloads in some bundles also carry a nonempty ResourceId.
    $dependencies=@(foreach ($node in $Xml.DocumentElement.SelectNodes("./*[local-name()='Dependencies']/*[local-name()='PackageDependency']")) {
        $optional=@($node.Attributes | Where-Object {$_.LocalName -eq 'Optional' -and $_.Value -in @('true','1')})
        if ($optional.Count) { continue }
        $depName=$node.GetAttribute('Name'); $depPublisher=$node.GetAttribute('Publisher'); $min=$node.GetAttribute('MinVersion')
        if (-not $depPublisher) { $depPublisher=$publisher }
        if (-not $min) { $min='0.0.0.0' }
        if ($depName -notmatch '^[A-Za-z0-9.-]{3,50}$' -or $min -notmatch '^\d+\.\d+\.\d+\.\d+$') { throw "Invalid PackageDependency in $name." }
        [pscustomobject]@{Name=$depName;Publisher=$depPublisher;PublisherId=(Get-CPPublisherId $depPublisher);MinVersion=$min}
    })
    [pscustomobject]@{Name=$name;Publisher=$publisher;PublisherId=(Get-CPPublisherId $publisher);Version=$ver;Architecture=$arch;IsFramework=[bool]($frameworkNode -and $frameworkNode.InnerText -in @('true','1'));IsResource=[bool]($resourceNode -and $resourceNode.InnerText -in @('true','1'));Dependencies=$dependencies}
}

function Get-CPBundleNodes([System.Xml.XmlDocument]$Xml) {
    $Xml.DocumentElement.SelectNodes("./*[local-name()='Packages']/*[local-name()='Package']") | Where-Object {$_.GetAttribute('Type') -eq 'application'}
}

function Read-CPPackageIdentity([string]$Path) {
    Add-Type -AssemblyName System.IO.Compression -ErrorAction Stop
    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction Stop
    $zip=[IO.Compression.ZipFile]::OpenRead($Path)
    try {
        $bundle=$zip.Entries | Where-Object {$_.FullName -ieq 'AppxMetadata/AppxBundleManifest.xml'} | Select-Object -First 1
        if ($bundle) {
            $xml=Read-CPZipXml $bundle
            $identity=$xml.DocumentElement.SelectSingleNode("./*[local-name()='Identity']")
            if (-not $identity) { throw 'Bundle Identity is missing.' }
            $publisher=$identity.GetAttribute('Publisher')
            $arches=@(Get-CPBundleNodes $xml | ForEach-Object { $a=$_.GetAttribute('Architecture').ToLowerInvariant(); if ($a) {$a} else {'neutral'} } | Sort-Object -Unique)
            if (-not $arches.Count) { throw 'Bundle contains no application payloads.' }
            return [pscustomobject]@{Name=$identity.GetAttribute('Name');Version=$identity.GetAttribute('Version');Publisher=$publisher;PublisherId=(Get-CPPublisherId $publisher);IsBundle=$true;Architectures=$arches;IsResource=$false}
        }
        $entry=$zip.Entries | Where-Object {$_.FullName -ieq 'AppxManifest.xml'} | Select-Object -First 1
        $data=Get-CPManifestData (Read-CPZipXml $entry)
        [pscustomobject]@{Name=$data.Name;Version=$data.Version;Publisher=$data.Publisher;PublisherId=$data.PublisherId;IsBundle=$false;Architectures=@($data.Architecture);IsResource=$data.IsResource}
    } finally { $zip.Dispose() }
}

function Read-CPPackagePayloads {
    param([string]$Path,[ValidateSet('x64','x86','arm64')][string]$TargetArchitecture)
    # Read the actual inner AppxManifest.xml, not the bundle's metadata-only
    # manifest. No files are extracted using archive-supplied paths.
    $outer=Read-CPPackageIdentity $Path
    $zip=[IO.Compression.ZipFile]::OpenRead($Path)
    try {
        if (-not $outer.IsBundle) {
            $data=Get-CPManifestData (Read-CPZipXml ($zip.Entries | Where-Object {$_.FullName -ieq 'AppxManifest.xml'} | Select-Object -First 1))
            if ($data.Architecture -notin @($TargetArchitecture,'neutral') -or $data.IsResource) { throw "No usable $TargetArchitecture payload in $Path." }
            return $data
        }
        $bundle=Read-CPZipXml ($zip.Entries | Where-Object {$_.FullName -ieq 'AppxMetadata/AppxBundleManifest.xml'} | Select-Object -First 1)
        $nodes=@(Get-CPBundleNodes $bundle)
        $matches=@($nodes | Where-Object {$_.GetAttribute('Architecture') -ieq $TargetArchitecture})
        if (-not $matches.Count) { $matches=@($nodes | Where-Object {$_.GetAttribute('Architecture') -in @('neutral','')}) }
        if (-not $matches.Count) { throw "Bundle has no application payload for $TargetArchitecture." }
        foreach ($node in $matches) {
            $file=$node.GetAttribute('FileName')
            $entry=$zip.Entries | Where-Object {$_.FullName -ceq $file} | Select-Object -First 1
            if (-not $entry) { throw "Bundle payload $file is missing (a flat bundle is not supported)." }
            $temp=[IO.Path]::GetTempFileName()
            try {
                $inputStream=$entry.Open()
                try {
                    $outputStream=[IO.File]::Open($temp,[IO.FileMode]::Create,[IO.FileAccess]::Write,[IO.FileShare]::None)
                    try { $inputStream.CopyTo($outputStream) } finally { $outputStream.Dispose() }
                } finally { $inputStream.Dispose() }
                $inner=[IO.Compression.ZipFile]::OpenRead($temp)
                try {
                    $data=Get-CPManifestData (Read-CPZipXml ($inner.Entries | Where-Object {$_.FullName -ieq 'AppxManifest.xml'} | Select-Object -First 1))
                    if ($data.Name -cne $outer.Name -or $data.PublisherId -cne $outer.PublisherId -or $data.IsResource -or $data.Architecture -notin @($TargetArchitecture,'neutral') -or [version]$data.Version -ne [version]($node.GetAttribute('Version'))) { throw "Unexpected manifest identity in bundle payload $file." }
                    $data
                } finally { $inner.Dispose() }
            } finally { Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue }
        }
    } finally { $zip.Dispose() }
}

function Assert-CPPackage {
    param([string]$Path,$Candidate,[string]$TargetArchitecture,[string]$RequiredPublisherId,[string]$MinimumVersion,[switch]$FrameworkOnly)
    $actual=Get-CPFileDigest -Path $Path -Algorithm $Candidate.DigestAlgorithm
    if ($actual -cne $Candidate.Digest) { throw 'Downloaded content does not match the Microsoft FileDigest.' }
    $id=Read-CPPackageIdentity $Path
    $expectedName=if ($Candidate.PackageName) {$Candidate.PackageName} else {$script:PackageName}
    if ($id.Name -ine $expectedName -or [version]$id.Version -ne [version]$Candidate.Version -or $id.IsResource) { throw "Package identity/version does not match $expectedName $($Candidate.Version)." }
    if ($expectedName -eq $script:PackageName) { $RequiredPublisherId='8wekyb3d8bbwe' }
    if ($RequiredPublisherId -and $id.PublisherId -cne $RequiredPublisherId) { throw "Package publisher does not match $expectedName." }
    if ($Candidate.PublisherId -and $id.PublisherId -cne $Candidate.PublisherId) { throw 'Package publisher does not match the Store metadata.' }
    if ($id.IsBundle -ne ($Candidate.Extension -in @('.appxbundle','.msixbundle'))) { throw 'Package type does not match the Store metadata.' }
    if ($TargetArchitecture -ne 'All' -and $TargetArchitecture -notin $id.Architectures -and 'neutral' -notin $id.Architectures) { throw "Package does not contain application payload for $TargetArchitecture." }
    if ($TargetArchitecture -eq 'All' -and -not @($id.Architectures | Where-Object {$_ -in @('x64','x86','arm64','neutral')}).Count) { throw 'Package contains no supported application architecture.' }
    if (-not $id.IsBundle -and $Candidate.Architecture -ne 'neutral' -and $Candidate.Architecture -notin $id.Architectures) { throw 'Package architecture does not match the Store metadata.' }
    if ($FrameworkOnly) {
        $payloads=@(Read-CPPackagePayloads -Path $Path -TargetArchitecture $TargetArchitecture)
        foreach ($payload in $payloads) {
            if (-not $payload.IsFramework -or ($MinimumVersion -and [version]$payload.Version -lt [version]$MinimumVersion)) { throw "Framework $expectedName does not meet the manifest's minimum version/type requirement." }
        }
    }
    $id
}

function Get-CPPackageFileName($Candidate) {
    if ($Candidate.PackageName -eq $script:PackageName) { return ('{0}_{1}_{2}{3}' -f $Candidate.PackageName,$Candidate.Version,$Candidate.Architecture,$Candidate.Extension) }
    $digestTag=([BitConverter]::ToString([Convert]::FromBase64String($Candidate.Digest))).Replace('-','').ToLowerInvariant()
    return ('{0}_{1}_{2}_{3}{4}' -f $Candidate.PackageName,$Candidate.Version,$Candidate.Architecture,$digestTag,$Candidate.Extension)
}

function Find-CPExisting {
    param([string]$Folder,[object[]]$Candidates,[string]$TargetArchitecture,[string]$RequiredPublisherId,[string]$MinimumVersion,[switch]$FrameworkOnly)
    if (-not (Test-Path -LiteralPath $Folder -PathType Container)) { return }
    $files=@(Get-ChildItem -LiteralPath $Folder -File -ErrorAction Stop | Where-Object {$_.Extension -in $script:Extensions})
    foreach ($candidate in $Candidates) {
        $name=Get-CPPackageFileName $candidate
        $ordered=@($files | Where-Object {$_.Extension -eq $candidate.Extension} | Sort-Object -Property @{Expression={$_.Name -eq $name};Descending=$true})
        foreach ($file in $ordered) {
            try {
                $identity=Assert-CPPackage -Path $file.FullName -Candidate $candidate -TargetArchitecture $TargetArchitecture -RequiredPublisherId $RequiredPublisherId -MinimumVersion $MinimumVersion -FrameworkOnly:$FrameworkOnly
                return [pscustomobject]@{Path=$file.FullName;Candidate=$candidate;Identity=$identity}
            } catch { Write-Verbose "Local file did not match $($candidate.PackageName) $($candidate.Version): $($file.Name)" }
        }
    }
}

function New-CPResult {
    param([string]$Status,$Candidate,[string]$Path,[string]$Folder)
    [pscustomobject]@{
        Status=$Status; Name=$Candidate.PackageName; Version=$Candidate.Version; FilePath=$Path; DownloadFolder=$Folder
        Architecture=$Candidate.Architecture; Channels=$Candidate.ReleaseChannel; LastChangeOffsets=$Candidate.LastChangeOffsets
        UpdateID=$Candidate.UpdateID; Revision=$Candidate.Revision; DigestAlgorithm=$Candidate.DigestAlgorithm; FileDigest=$Candidate.Digest
        Verified=($Status -in @('Downloaded','Current'))
    }
}

function Get-CPTransferRemaining {
    param([Diagnostics.Stopwatch]$Clock,[int]$TimeoutSeconds)
    $remaining=[int][Math]::Ceiling(($TimeoutSeconds*1000)-$Clock.Elapsed.TotalMilliseconds)
    if ($remaining -le 0) { throw "Download exceeded the $TimeoutSeconds second time limit." }
    return $remaining
}

function Wait-CPTransferTask {
    param([System.Threading.Tasks.Task]$Task,[Diagnostics.Stopwatch]$Clock,[int]$TimeoutSeconds)
    # ResponseHeadersRead only bounds the header request. Bound every read as well,
    # including on .NET Framework streams that may not honour cancellation promptly.
    $wait=[int][Math]::Min(60000,(Get-CPTransferRemaining -Clock $Clock -TimeoutSeconds $TimeoutSeconds))
    if (-not $Task.Wait($wait)) { throw 'Download stalled or exceeded its time limit.' }
    $Task.GetAwaiter().GetResult()
}

function Get-CPRedirectUrl {
    param([string]$CurrentUrl,[string]$Location)
    if ([string]::IsNullOrWhiteSpace($Location)) { throw 'CDN redirect has no Location.' }
    $next=[uri]::new([uri]$CurrentUrl,$Location)
    if (-not (Test-CPMicrosoftUrl $next.AbsoluteUri)) { throw 'CDN redirect points outside the approved Microsoft download hosts.' }
    if (([uri]$CurrentUrl).Scheme -eq 'https' -and $next.Scheme -ne 'https') { throw 'HTTPS to HTTP CDN redirect refused.' }
    $next.AbsoluteUri
}

function Write-CPTransferProgress {
    param([string]$Label,[string]$Method,[long]$Bytes,[long]$Total,[Diagnostics.Stopwatch]$Clock,[switch]$Finished)
    $rate=($Bytes/1MB)/[Math]::Max(0.001,$Clock.Elapsed.TotalSeconds)
    $size='{0:N1} MiB' -f ($Bytes/1MB)
    if ($Total -gt 0) { $size+=' / {0:N1} MiB' -f ($Total/1MB) }
    $status='{0}: {1} | {2:N2} MiB/s' -f $Method,$size,$rate
    $percent=-1
    if ($Finished) { $percent=100; $status+=' | Transfer complete; verifying package' }
    elseif ($Total -gt 0) { $percent=[int][Math]::Min(99,[Math]::Floor(100.0*$Bytes/$Total)) }
    Write-Progress -Id 1 -Activity $Label -Status $status -PercentComplete $percent
}

function Invoke-CPHttpTransfer {
    param([string]$Url,[string]$Path,[string]$Label,[int]$TimeoutSeconds)
    Add-Type -AssemblyName System.Net.Http
    $clock=[Diagnostics.Stopwatch]::StartNew()
    $handler=$null; $client=$null; $cancel=$null; $response=$null; $source=$null; $destination=$null
    try {
        $handler=[System.Net.Http.HttpClientHandler]::new()
        $handler.AllowAutoRedirect=$false
        $client=[System.Net.Http.HttpClient]::new($handler)
        $client.Timeout=[TimeSpan]::FromSeconds([Math]::Min(60,$TimeoutSeconds))
        $cancel=[System.Threading.CancellationTokenSource]::new()
        $cancel.CancelAfter([TimeSpan]::FromSeconds($TimeoutSeconds))
        for ($hop=0; $hop -le 5; $hop++) {
            $task=$client.GetAsync($Url,[System.Net.Http.HttpCompletionOption]::ResponseHeadersRead,$cancel.Token)
            $response=Wait-CPTransferTask -Task $task -Clock $clock -TimeoutSeconds $TimeoutSeconds
            $code=[int]$response.StatusCode
            if ($code -in @(301,302,303,307,308)) {
                if ($hop -eq 5) { throw 'Too many Microsoft CDN redirects.' }
                $Url=Get-CPRedirectUrl -CurrentUrl $Url -Location ([string]$response.Headers.Location)
                $response.Dispose(); $response=$null
                continue
            }
            [void]$response.EnsureSuccessStatusCode()
            if ($code -ne 200) { throw "Unexpected HTTP status $code for a complete package download." }
            break
        }
        $total=[long]$response.Content.Headers.ContentLength
        $source=Wait-CPTransferTask -Task ($response.Content.ReadAsStreamAsync()) -Clock $clock -TimeoutSeconds $TimeoutSeconds
        $destination=[IO.FileStream]::new($Path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None,1048576,[IO.FileOptions]::SequentialScan)
        $buffer=New-Object byte[] 1048576
        [long]$bytes=0; $lastProgress=-1000.0
        while ($true) {
            $task=$source.ReadAsync($buffer,0,$buffer.Length,$cancel.Token)
            $count=Wait-CPTransferTask -Task $task -Clock $clock -TimeoutSeconds $TimeoutSeconds
            if ($count -eq 0) { break }
            $destination.Write($buffer,0,$count)
            $bytes+=$count
            if ($total -gt 0 -and $bytes -gt $total) { throw 'Download exceeds the HTTP Content-Length.' }
            if (($clock.Elapsed.TotalMilliseconds-$lastProgress) -ge 1000) {
                Write-CPTransferProgress -Label $Label -Method 'HttpClient' -Bytes $bytes -Total $total -Clock $clock
                $lastProgress=$clock.Elapsed.TotalMilliseconds
            }
        }
        $destination.Dispose(); $destination=$null
        if ($bytes -le 0 -or ($total -gt 0 -and $bytes -ne $total)) { throw 'Incomplete Microsoft CDN response.' }
        Write-CPTransferProgress -Label $Label -Method 'HttpClient' -Bytes $bytes -Total $total -Clock $clock -Finished
        Write-Verbose ('HttpClient transferred {0:N1} MiB in {1:N2}s ({2:N2} MiB/s).' -f ($bytes/1MB),$clock.Elapsed.TotalSeconds,(($bytes/1MB)/[Math]::Max(0.001,$clock.Elapsed.TotalSeconds)))
    } finally {
        if ($cancel) { $cancel.Cancel() }
        if ($destination) { $destination.Dispose() }
        if ($source) { $source.Dispose() }
        if ($response) { $response.Dispose() }
        if ($client) { $client.Dispose() } elseif ($handler) { $handler.Dispose() }
        if ($cancel) { $cancel.Dispose() }
        $clock.Stop()
    }
}

function Get-CPCurlPath {
    # Resolve the built-in Windows binary, not a PowerShell alias or executable
    # found in an arbitrary working directory. Sysnative supports 32-bit hosts.
    if (-not $env:SystemRoot) { throw 'curl mode requires Windows.' }
    foreach ($relative in @('Sysnative\curl.exe','System32\curl.exe')) {
        $candidate=Join-Path $env:SystemRoot $relative
        if ([IO.File]::Exists($candidate)) { return $candidate }
    }
    throw 'Windows curl.exe was not found. Use -DownloadMethod HttpClient.'
}

function Invoke-CPCurlTransfer {
    param([string]$Url,[string]$Path,[string]$Label,[int]$TimeoutSeconds)
    $exe=Get-CPCurlPath
    $clock=[Diagnostics.Stopwatch]::StartNew()
    try {
        for ($hop=0; $hop -le 5; $hop++) {
            # No shell, no user curl configuration, no automatic redirects.
            # Manually validate each redirect against the same Microsoft allowlist.
            if ($Url -match '["\r\n\\]' -or $Path -match '["\r\n]') { throw 'Invalid character in curl URL or output path.' }
            $remaining=[Math]::Max(1,[Math]::Ceiling((Get-CPTransferRemaining -Clock $clock -TimeoutSeconds $TimeoutSeconds)/1000.0))
            $seconds=$remaining.ToString([Globalization.CultureInfo]::InvariantCulture)
            $psi=[Diagnostics.ProcessStartInfo]::new()
            $psi.FileName=$exe
            $psi.Arguments='--disable --globoff --silent --show-error --fail --connect-timeout 20 --speed-time 60 --speed-limit 1 --max-time '+$seconds+' --proto =http,https --output "'+$Path+'" --write-out "%{http_code}\n%{redirect_url}" -- "'+$Url+'"'
            $psi.UseShellExecute=$false; $psi.CreateNoWindow=$true
            $psi.RedirectStandardOutput=$true; $psi.RedirectStandardError=$true
            $process=[Diagnostics.Process]::new(); $process.StartInfo=$psi
            $started=$false
            try {
                $started=$process.Start()
                if (-not $started) { throw 'Could not start curl.exe.' }
                $stdout=$process.StandardOutput.ReadToEndAsync()
                $stderr=$process.StandardError.ReadToEndAsync()
                while (-not $process.WaitForExit(1000)) {
                    [void](Get-CPTransferRemaining -Clock $clock -TimeoutSeconds $TimeoutSeconds)
                    $bytes=if ([IO.File]::Exists($Path)) { ([IO.FileInfo]::new($Path)).Length } else { 0 }
                    Write-CPTransferProgress -Label $Label -Method 'Curl' -Bytes $bytes -Total 0 -Clock $clock
                }
                $outText=$stdout.GetAwaiter().GetResult()
                $errText=$stderr.GetAwaiter().GetResult()
                if ($process.ExitCode -ne 0) { throw "curl.exe failed (exit code $($process.ExitCode)): $($errText.Trim())" }
                $parts=$outText -split '\r?\n',2
                $code=[int]$parts[0]
                if ($code -in @(301,302,303,307,308)) {
                    if ($hop -eq 5) { throw 'Too many Microsoft CDN redirects.' }
                    if ($parts.Count -lt 2) { throw 'CDN redirect has no Location.' }
                    $Url=Get-CPRedirectUrl -CurrentUrl $Url -Location $parts[1].Trim()
                    if ([IO.File]::Exists($Path)) { [IO.File]::Delete($Path) }
                    continue
                }
                if ($code -ne 200) { throw "Unexpected HTTP status $code for a complete package download." }
                if (-not [IO.File]::Exists($Path)) { throw 'curl did not produce a package file.' }
                $bytes=([IO.FileInfo]::new($Path)).Length
                if ($bytes -le 0) { throw 'curl returned an empty package file.' }
                Write-CPTransferProgress -Label $Label -Method 'Curl' -Bytes $bytes -Total $bytes -Clock $clock -Finished
                Write-Verbose ('Curl transferred {0:N1} MiB in {1:N2}s ({2:N2} MiB/s).' -f ($bytes/1MB),$clock.Elapsed.TotalSeconds,(($bytes/1MB)/[Math]::Max(0.001,$clock.Elapsed.TotalSeconds)))
                return
            } finally {
                if ($started -and -not $process.HasExited) { $process.Kill(); [void]$process.WaitForExit(5000) }
                $process.Dispose()
            }
        }
    } finally { $clock.Stop() }
}

function Invoke-CPFileTransfer {
    param([string]$Url,[string]$Path,[string]$Label)
    if (-not (Test-CPMicrosoftUrl $Url)) { throw 'Download URL is not an approved Microsoft CDN location.' }
    if ($DownloadMethod -eq 'Curl') {
        Invoke-CPCurlTransfer -Url $Url -Path $Path -Label $Label -TimeoutSeconds $DownloadTimeoutSec
    } else {
        Invoke-CPHttpTransfer -Url $Url -Path $Path -Label $Label -TimeoutSeconds $DownloadTimeoutSec
    }
}

function Save-CPPackage {
    param([string]$Folder,[object[]]$Candidates,[string]$TargetArchitecture,[bool]$Redownload=$false,[bool]$OnlyCheck=$false,[string]$RequiredPublisherId,[string]$MinimumVersion,[switch]$FrameworkOnly)
    if ($Candidates.Count -eq 0) { throw 'No candidate was supplied.' }
    $packageName=$Candidates[0].PackageName
    if (-not $Redownload -or $OnlyCheck) {
        $existing=Find-CPExisting -Folder $Folder -Candidates $Candidates -TargetArchitecture $TargetArchitecture -RequiredPublisherId $RequiredPublisherId -MinimumVersion $MinimumVersion -FrameworkOnly:$FrameworkOnly
        if ($existing) { return (New-CPResult -Status 'Current' -Candidate $existing.Candidate -Path $existing.Path -Folder $Folder) }
    }
    if ($OnlyCheck) { return (New-CPResult -Status 'UpdateAvailable' -Candidate $Candidates[0] -Path '' -Folder $Folder) }
    if ($DownloadMethod -eq 'Curl') { [void](Get-CPCurlPath) }
    [void][IO.Directory]::CreateDirectory($Folder)
    $errors=New-Object 'System.Collections.Generic.List[string]'
    try {
        foreach ($candidate in $Candidates) {
            for ($attempt=1; $attempt -le 3; $attempt++) {
                Write-Progress -Id 1 -Activity "Downloading $packageName $($candidate.Version)" -Status "Resolving Microsoft CDN URL (attempt $attempt of 3)" -PercentComplete -1
                try { $urls=@(Get-CPFileLocations -Candidate $candidate) }
                catch {
                    $errors.Add("$($candidate.UpdateID): $($_.Exception.Message)")
                    if ($attempt -lt 3) { Start-Sleep -Seconds (2*$attempt) }
                    continue
                }
                foreach ($url in $urls) {
                    $tmp=Join-Path $Folder ('.CP_'+[guid]::NewGuid().ToString('N')+'.part')
                    try {
                        Write-Progress -Id 1 -Activity "Downloading $packageName $($candidate.Version)" -Status "Downloading and validating $($candidate.Architecture) package (attempt $attempt of 3)" -PercentComplete -1
                        Invoke-CPFileTransfer -Url $url -Path $tmp -Label "Downloading $packageName $($candidate.Version)"
                        $identity=Assert-CPPackage -Path $tmp -Candidate $candidate -TargetArchitecture $TargetArchitecture -RequiredPublisherId $RequiredPublisherId -MinimumVersion $MinimumVersion -FrameworkOnly:$FrameworkOnly
                        $name=Get-CPPackageFileName $candidate
                        $destination=Join-Path $Folder $name
                        Move-Item -LiteralPath $tmp -Destination $destination -Force -ErrorAction Stop
                        return (New-CPResult -Status 'Downloaded' -Candidate $candidate -Path $destination -Folder $Folder)
                    } catch {
                        $errors.Add("$($candidate.UpdateID) / attempt ${attempt}: $($_.Exception.Message)")
                        Write-Verbose "Candidate $packageName $($candidate.Version) failed validation/download: $($_.Exception.Message)"
                    } finally { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } }
                }
                if ($attempt -lt 3) { Start-Sleep -Seconds (2*$attempt) }
            }
        }
        $last=if ($errors.Count) { $errors[$errors.Count-1] } else { 'No valid payload returned.' }
        throw "Could not download and verify $packageName $($Candidates[0].Version). Last error: $last"
    } finally { Write-Progress -Id 1 -Activity "Downloading $packageName" -Completed }
}

function Get-CPDependencyCandidates {
    param($Requirement,[string]$TargetArchitecture,[object[]]$Pool)
    $Pool | Where-Object {
        $_.PackageName -ieq $Requirement.Name -and
        (-not $_.PublisherId -or $_.PublisherId -ceq $Requirement.PublisherId) -and
        $_.Architecture -in @($TargetArchitecture,'neutral') -and
        [version]$_.Version -ge [version]$Requirement.MinVersion
    } | Sort-Object -Property @(
        @{Expression={[version]$_.Version};Descending=$true},
        @{Expression={$_.Architecture -eq $TargetArchitecture};Descending=$true},
        @{Expression={$_.ReleaseChannel -split ',' -contains 'Retail'};Descending=$true},
        @{Expression={$_.MaxDownloadSize};Descending=$true}
    )
}

function Save-CPDependencySet {
    param([string]$AppPath,[string]$Folder,[string]$TargetArchitecture,[object[]]$Pool,[bool]$Redownload=$false,[bool]$OnlyCheck=$false)
    $identity=Read-CPPackageIdentity $AppPath
    $architectures=if ($TargetArchitecture -eq 'All') {
        @('x64','x86','arm64') | Where-Object {$_ -in $identity.Architectures -or 'neutral' -in $identity.Architectures}
    } else { @($TargetArchitecture) }
    if (-not @($architectures).Count) { throw 'The downloaded bundle has no supported x64, x86 or arm64 payload.' }
    $queue=New-Object 'System.Collections.Generic.Queue[object]'
    $resolved=@{}
    $depFolder=Join-Path $Folder 'Dependencies'
    foreach ($arch in @($architectures)) {
        foreach ($payload in @(Read-CPPackagePayloads -Path $AppPath -TargetArchitecture $arch)) {
            foreach ($req in $payload.Dependencies) { $queue.Enqueue([pscustomobject]@{Requirement=$req;Architecture=$arch}) }
        }
    }
    $steps=0
    try {
        while ($queue.Count) {
            $steps++
            if ($steps -gt 512) { throw 'Dependency graph exceeded the safety limit.' }
            $item=$queue.Dequeue(); $req=$item.Requirement; $arch=$item.Architecture
            $key='{0}|{1}|{2}' -f $req.Name,$req.PublisherId,$arch
            if ($resolved.ContainsKey($key)) {
                $previous=$resolved[$key]
                if ([version]$previous.MinVersion -ge [version]$req.MinVersion) { continue }
                if ($previous.Verified -and [version]$previous.PayloadVersion -ge [version]$req.MinVersion) { $previous.MinVersion=$req.MinVersion; continue }
            }
            Write-Progress -Id 2 -Activity 'Resolving manifest dependencies' -Status "$($req.Name) >= $($req.MinVersion) ($arch)" -PercentComplete -1
            $candidates=@(Get-CPDependencyCandidates -Requirement $req -TargetArchitecture $arch -Pool $Pool)
            if (-not $candidates.Count) {
                if (-not $OnlyCheck) { throw "Required dependency $($req.Name) >= $($req.MinVersion) ($arch, publisher $($req.PublisherId)) was not found in the selected Microsoft Store metadata. Installation was not attempted. The Company Portal file remains in $Folder." }
                $resolved[$key]=[pscustomobject]@{Name=$req.Name;Publisher=$req.Publisher;PublisherId=$req.PublisherId;Architecture=$arch;MinVersion=$req.MinVersion;PayloadVersion='';Version='';FilePath='';Status='NotInCatalog';Verified=$false;FileDigest='';DigestAlgorithm=''}
                continue
            }
            $dep=Save-CPPackage -Folder $depFolder -Candidates $candidates -TargetArchitecture $arch -Redownload $Redownload -OnlyCheck $OnlyCheck -RequiredPublisherId $req.PublisherId -MinimumVersion $req.MinVersion -FrameworkOnly
            $payloadVersion=''
            if ($dep.Verified) {
                $payloads=@(Read-CPPackagePayloads -Path $dep.FilePath -TargetArchitecture $arch)
                $payloadVersion=($payloads | Sort-Object -Property @{Expression={[version]$_.Version}} | Select-Object -First 1).Version
                foreach ($payload in $payloads) {
                    foreach ($child in $payload.Dependencies) { $queue.Enqueue([pscustomobject]@{Requirement=$child;Architecture=$arch}) }
                }
            }
            $resolved[$key]=[pscustomobject]@{Name=$req.Name;Publisher=$req.Publisher;PublisherId=$req.PublisherId;Architecture=$arch;MinVersion=$req.MinVersion;PayloadVersion=$payloadVersion;Version=$dep.Version;FilePath=$dep.FilePath;Status=$dep.Status;Verified=$dep.Verified;FileDigest=$dep.FileDigest;DigestAlgorithm=$dep.DigestAlgorithm}
        }
    } finally { Write-Progress -Id 2 -Activity 'Resolving manifest dependencies' -Completed }
    @($resolved.Values | Sort-Object Name,Architecture)
}

function Get-CPNativeArchitecture {
    $value=$env:PROCESSOR_ARCHITEW6432
    if (-not $value) { $value=$env:PROCESSOR_ARCHITECTURE }
    switch ($value) { 'AMD64' { 'x64' }; 'x86' { 'x86' }; 'ARM64' { 'arm64' }; default { throw "Cannot determine native Windows architecture: $value" } }
}

function Initialize-CPAppx {
    # The Windows Appx module is a Windows PowerShell module. On PowerShell 7,
    # use the built-in Windows PowerShell compatibility layer if needed.
    if ($script:CPAppxReady) { return }
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Import-Module Appx -UseWindowsPowerShell -Global -ErrorAction Stop
    } else { Import-Module Appx -Global -ErrorAction Stop }
    if (-not (Get-Command Get-AppxPackage -ErrorAction SilentlyContinue) -or -not (Get-Command Add-AppxPackage -ErrorAction SilentlyContinue)) { throw 'Windows Appx deployment cmdlets are unavailable.' }
    $script:CPAppxReady=$true
}

function Assert-CPInstallContext([string]$TargetArchitecture) {
    $native=Get-CPNativeArchitecture
    if ($TargetArchitecture -ne $native) { throw "Installation requires the native Windows architecture ($native). Select -Architecture $native. All is a download-only option." }
    $sid=[Security.Principal.WindowsIdentity]::GetCurrent().User.Value
    if ($sid -in @('S-1-5-18','S-1-5-19','S-1-5-20')) { throw 'Install and Update register the app for the current Windows user. Do not run deployment as SYSTEM, Local Service or Network Service.' }
    Initialize-CPAppx
}

function Get-CPInstalled {
    Get-AppxPackage -Name $script:PackageName -PackageTypeFilter Main -ErrorAction Stop | Where-Object {$_.PackageFamilyName -eq $script:PackageFamily} | Sort-Object -Property @{Expression={[version]$_.Version};Descending=$true} | Select-Object -First 1
}

function Install-CPDownloadedPackage {
    param($Result,[object[]]$Dependencies,[string]$TargetArchitecture,[bool]$UpdateOnly,[bool]$CloseApp)
    Assert-CPInstallContext $TargetArchitecture
    $installed=Get-CPInstalled
    $before=if ($installed) {[string]$installed.Version} else {''}
    $payloads=@(Read-CPPackagePayloads -Path $Result.FilePath -TargetArchitecture $TargetArchitecture)
    $versions=@($payloads.Version | Sort-Object -Unique)
    if ($versions.Count -ne 1) { throw 'Bundle contains different application versions for the target architecture. Cannot safely compare installed version.' }
    $targetVersion=[version]$versions[0]
    $outcome=if ($UpdateOnly -and -not $installed) {'NotInstalled'} elseif ($installed -and [version]$before -gt $targetVersion) {'NewerVersionInstalled'} elseif ($installed -and [version]$before -eq $targetVersion) {'AlreadyInstalled'} else {''}
    if ($outcome) { return [pscustomobject]@{Status=$outcome;PreviousVersion=$before;InstalledVersion=$before;TargetVersion=[string]$targetVersion;DependencyPathsUsed=@()} }
    $frameworks=@(Get-AppxPackage -PackageTypeFilter Framework -ErrorAction Stop)
    $paths=@(foreach ($dep in $Dependencies) {
        if (-not $dep.Verified -or -not $dep.FilePath) { throw "Dependency $($dep.Name) was not verified. Installation was not attempted." }
        if ((Get-CPFileDigest -Path $dep.FilePath -Algorithm $dep.DigestAlgorithm) -cne $dep.FileDigest) { throw "Dependency file changed after verification: $($dep.FilePath)" }
        $satisfied=@($frameworks | Where-Object {
            $_.Name -ieq $dep.Name -and $_.PublisherId -ceq $dep.PublisherId -and
            ([string]$_.Architecture).ToLowerInvariant() -in @($TargetArchitecture,'neutral') -and
            [version]$_.Version -ge [version]$dep.MinVersion
        })
        if (-not $satisfied.Count) { $dep.FilePath }
    })
    $paths=@($paths | Sort-Object -Unique)
    if ((Get-CPFileDigest -Path $Result.FilePath -Algorithm $Result.DigestAlgorithm) -cne $Result.FileDigest) { throw 'Company Portal file changed after verification.' }
    $parameters=@{Path=$Result.FilePath;ErrorAction='Stop'}
    if ($paths.Count) { $parameters.DependencyPath=[string[]]$paths }
    if ($CloseApp) { $parameters.ForceTargetApplicationShutdown=$true }
    Write-Progress -Id 3 -Activity 'Installing Company Portal' -Status "Registering application version $targetVersion for the current user" -PercentComplete -1
    try {
        # Add-AppxPackage updates an existing package of the same family. Do NOT
        # use its -Update flag: that flag refers to dependency package updates.
        # Never uninstall, use -AllowUnsigned or force a downgrade.
        Add-AppxPackage @parameters | Out-Null
        $after=Get-CPInstalled
        if (-not $after -or [version]$after.Version -lt $targetVersion) { throw 'Appx deployment returned but the expected Company Portal version is not registered for this user.' }
        $outcome=if ($installed) {'Updated'} else {'Installed'}
        [pscustomobject]@{Status=$outcome;PreviousVersion=$before;InstalledVersion=[string]$after.Version;TargetVersion=[string]$targetVersion;DependencyPathsUsed=$paths}
    } finally { Write-Progress -Id 3 -Activity 'Installing Company Portal' -Completed }
}

function Invoke-CPDownloadAction {
    param([string]$Folder,[object[]]$Candidates,[object[]]$DependencyPool,[string]$TargetArchitecture,[bool]$Redownload=$false,[bool]$OnlyCheck=$false,[bool]$WithDependencies=$false,[bool]$DoInstall=$false,[bool]$UpdateOnly=$false,[bool]$CloseApp=$false)
    if ($DoInstall -or $UpdateOnly) { Assert-CPInstallContext $TargetArchitecture; $WithDependencies=$true }
    $result=Save-CPPackage -Folder $Folder -Candidates $Candidates -TargetArchitecture $TargetArchitecture -Redownload $Redownload -OnlyCheck $OnlyCheck
    $deps=@(); $dependencyStatus='NotRequested'; $deployment=$null
    if ($WithDependencies) {
        if ($result.Verified) {
            $deps=@(Save-CPDependencySet -AppPath $result.FilePath -Folder $Folder -TargetArchitecture $TargetArchitecture -Pool $DependencyPool -Redownload $Redownload -OnlyCheck $OnlyCheck)
            $missing=@($deps | Where-Object {-not $_.Verified})
            if ($missing.Count) { $dependencyStatus='Incomplete'; $result.Status='UpdateAvailable' }
            else { $dependencyStatus='Complete' }
        } else { $dependencyStatus='NotChecked' }
    }
    if ($DoInstall -or $UpdateOnly) {
        if ($dependencyStatus -ne 'Complete') { throw 'Dependency verification is incomplete. Installation was not attempted.' }
        $deployment=Install-CPDownloadedPackage -Result $result -Dependencies $deps -TargetArchitecture $TargetArchitecture -UpdateOnly $UpdateOnly -CloseApp $CloseApp
    }
    $result | Add-Member -NotePropertyName DependencyStatus -NotePropertyValue $dependencyStatus
    $result | Add-Member -NotePropertyName Dependencies -NotePropertyValue ([object[]]$deps)
    $result | Add-Member -NotePropertyName DependencyPaths -NotePropertyValue ([string[]]@($deps | Where-Object {$_.Verified} | ForEach-Object {$_.FilePath} | Sort-Object -Unique))
    $result | Add-Member -NotePropertyName InstallStatus -NotePropertyValue $(if ($deployment) {$deployment.Status} else {'NotRequested'})
    $result | Add-Member -NotePropertyName Deployment -NotePropertyValue $deployment
    $result
}

$script:Xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Company Portal Direct Downloader v5.0" Height="820" Width="1280"
        MinHeight="620" MinWidth="1000" WindowStartupLocation="CenterScreen"
        Background="#F5F7FA" FontFamily="Segoe UI" FontSize="13">
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="15,8"/><Setter Property="Margin" Value="0,0,8,0"/>
            <Setter Property="Background" Value="#FFFFFF"/><Setter Property="BorderBrush" Value="#BCC5D0"/>
        </Style>
    </Window.Resources>
    <Grid Margin="22">
        <Grid.RowDefinitions>
            <RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/>
            <RowDefinition Height="Auto"/><RowDefinition Height="*"/><RowDefinition Height="165"/>
        </Grid.RowDefinitions>

        <StackPanel Grid.Row="0" Margin="0,0,0,14">
            <TextBlock Text="Company Portal Direct Downloader" FontSize="25" FontWeight="SemiBold" Foreground="#10243E"/>
            <TextBlock Text="Microsoft Store catalog  >  Windows Update metadata  >  Microsoft Delivery CDN" Foreground="#56657A" Margin="0,4,0,0"/>
        </StackPanel>

        <Border Grid.Row="1" Background="White" CornerRadius="8" Padding="14" BorderBrush="#E2E6EA" BorderThickness="1" Margin="0,0,0,12">
            <Grid>
                <Grid.RowDefinitions>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                    <RowDefinition Height="Auto"/>
                </Grid.RowDefinitions>
                <Grid.ColumnDefinitions>
                    <ColumnDefinition Width="105"/>
                    <ColumnDefinition Width="205"/>
                    <ColumnDefinition Width="105"/>
                    <ColumnDefinition Width="150"/>
                    <ColumnDefinition Width="80"/>
                    <ColumnDefinition Width="130"/>
                    <ColumnDefinition Width="190"/>
                    <ColumnDefinition Width="*"/>
                </Grid.ColumnDefinitions>

                <TextBlock Grid.Row="0" Grid.Column="0" Text="Product ID" FontWeight="SemiBold" VerticalAlignment="Center"/>
                <TextBox x:Name="ProductIdBox" Grid.Row="0" Grid.Column="1" Text="9WZDNCRFJ3PZ" IsReadOnly="True" Padding="8,6" Margin="0,0,12,0" MinHeight="32"/>
                <TextBlock Grid.Row="0" Grid.Column="2" Text="Architecture" FontWeight="SemiBold" VerticalAlignment="Center"/>
                <ComboBox x:Name="ArchitectureBox" Grid.Row="0" Grid.Column="3" SelectedIndex="0" Padding="6,5" Margin="0,0,12,0" MinHeight="32">
                    <ComboBoxItem Content="x64"/><ComboBoxItem Content="x86"/><ComboBoxItem Content="arm64"/><ComboBoxItem Content="All"/>
                </ComboBox>
                <TextBlock Grid.Row="0" Grid.Column="4" Text="Market" FontWeight="SemiBold" VerticalAlignment="Center"/>
                <TextBox x:Name="MarketBox" Grid.Row="0" Grid.Column="5" Text="NL" Padding="8,6" Margin="0,0,12,0" MinHeight="32"/>

                <TextBlock Grid.Row="1" Grid.Column="0" Text="Version" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,10,0,0"/>
                <ComboBox x:Name="VersionBox" Grid.Row="1" Grid.Column="1" IsEditable="True" Text="Latest" Padding="6,5" Margin="0,10,12,0" MinHeight="32">
                    <ComboBoxItem Content="Latest"/>
                </ComboBox>
                <TextBlock Grid.Row="1" Grid.Column="2" Text="Store channel" FontWeight="SemiBold" VerticalAlignment="Center" Margin="0,10,0,0"/>
                <ComboBox x:Name="ChannelBox" Grid.Row="1" Grid.Column="3" SelectedIndex="0" Padding="6,5" Margin="0,10,12,0" MinHeight="32">
                    <ComboBoxItem Content="All channels" Tag="All"/>
                    <ComboBoxItem Content="Retail" Tag="Retail"/>
                    <ComboBoxItem Content="Release Preview" Tag="RP"/>
                    <ComboBoxItem Content="Insider Slow" Tag="WIS"/>
                    <ComboBoxItem Content="Insider Fast" Tag="WIF"/>
                </ComboBox>
                <Button x:Name="PublicQueryButton" Grid.Row="1" Grid.Column="6" Grid.ColumnSpan="2" Content="Reliable Scan" Background="#1769E0" Foreground="White" BorderBrush="#1769E0" HorizontalAlignment="Stretch" Margin="0,10,0,0" MinHeight="32"/>

                <Border Grid.Row="2" Grid.Column="0" Grid.ColumnSpan="8" BorderBrush="#EEF1F4" BorderThickness="0,1,0,0" Margin="0,13,0,0" Padding="0,12,0,0">
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="105"/><ColumnDefinition Width="205"/>
                            <ColumnDefinition Width="105"/><ColumnDefinition Width="150"/>
                            <ColumnDefinition Width="80"/><ColumnDefinition Width="*"/>
                        </Grid.ColumnDefinitions>
                        <TextBlock Grid.Column="0" Text="Installed" FontWeight="SemiBold" VerticalAlignment="Center"/>
                        <TextBlock x:Name="InstalledVersionText" Grid.Column="1" Text="Detecting..." Foreground="#374151" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                        <TextBlock Grid.Column="2" Text="Resolved" FontWeight="SemiBold" VerticalAlignment="Center"/>
                        <TextBlock x:Name="ResolvedVersionText" Grid.Column="3" Text="Not queried" Foreground="#374151" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                        <TextBlock Grid.Column="4" Text="Source" FontWeight="SemiBold" VerticalAlignment="Center"/>
                        <TextBlock x:Name="SourceText" Grid.Column="5" Text="Not queried" Foreground="#374151" VerticalAlignment="Center" TextTrimming="CharacterEllipsis"/>
                    </Grid>
                </Border>

                <Grid Grid.Row="3" Grid.Column="0" Grid.ColumnSpan="8" Margin="0,10,0,0">
                    <Grid.ColumnDefinitions><ColumnDefinition Width="105"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                    <TextBlock Grid.Column="0" Text="Folder" FontWeight="SemiBold" VerticalAlignment="Center"/>
                    <TextBox x:Name="FolderBox" Grid.Column="1" Padding="8,6" Margin="0,0,10,0"/>
                    <Button x:Name="BrowseButton" Grid.Column="2" Content="Browse..."/>
                </Grid>
            </Grid>
        </Border>

        <Border Grid.Row="2" Background="#FFF8E7" CornerRadius="8" Padding="11" BorderBrush="#F1D58A" BorderThickness="1" Margin="0,0,0,12">
            <TextBlock x:Name="EligibilityText" Text="All channels can include Insider builds. Retail limits the scan to the production channel. Latest means the highest version observed in the selected scan scope." TextWrapping="Wrap" Foreground="#5E4B16"/>
        </Border>

        <Border Grid.Row="3" Background="White" CornerRadius="8" Padding="12" BorderBrush="#E2E6EA" BorderThickness="1" Margin="0,0,0,12">
            <Grid>
                <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/><RowDefinition Height="Auto"/></Grid.RowDefinitions>
                <Grid.ColumnDefinitions><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="Auto"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                <Button x:Name="DownloadRecommendedButton" Grid.Row="0" Grid.Column="0" Content="Download Latest / Version" IsEnabled="False"/>
                <Button x:Name="DownloadSelectedButton" Grid.Row="0" Grid.Column="1" Content="Download Selected" IsEnabled="False"/>
                <Button x:Name="CopyUrlButton" Grid.Row="0" Grid.Column="2" Content="Copy Fresh URL" IsEnabled="False"/>
                <Button x:Name="ExportJsonButton" Grid.Row="0" Grid.Column="3" Content="Export Mapping" IsEnabled="False"/>
                <TextBlock x:Name="StatusText" Grid.Row="0" Grid.Column="4" Text="Ready" VerticalAlignment="Center" Foreground="#5F6B7A" Margin="8,0,12,0" TextTrimming="CharacterEllipsis"/>
                <Button x:Name="OpenFolderButton" Grid.Row="0" Grid.Column="5" Content="Open Download Folder"/>
                <WrapPanel Grid.Row="1" Grid.Column="0" Grid.ColumnSpan="6" Margin="0,12,0,0" VerticalAlignment="Center">
                    <CheckBox x:Name="IncludeDependenciesBox" Content="Include dependencies" IsChecked="True" Margin="0,0,24,0" VerticalAlignment="Center"/>
                    <TextBlock Text="After download:" Margin="0,0,8,0" VerticalAlignment="Center"/>
                    <ComboBox x:Name="DeploymentBox" Width="190" SelectedIndex="0" Margin="0,0,24,0">
                        <ComboBoxItem Content="Download only" Tag="Download"/>
                        <ComboBoxItem Content="Install or update" Tag="Install"/>
                        <ComboBoxItem Content="Update existing app only" Tag="Update"/>
                    </ComboBox>
                    <CheckBox x:Name="ForceCloseBox" Content="Close Company Portal if needed" VerticalAlignment="Center" Margin="0,0,24,0"/>
                    <TextBlock Text="Download method:" Margin="0,0,8,0" VerticalAlignment="Center"/>
                    <ComboBox x:Name="DownloadMethodBox" Width="105" SelectedIndex="0">
                        <ComboBoxItem Content="HttpClient" Tag="HttpClient"/>
                        <ComboBoxItem Content="Curl" Tag="Curl"/>
                    </ComboBox>
                </WrapPanel>
                <ProgressBar x:Name="ProgressBar" Grid.Row="2" Grid.Column="0" Grid.ColumnSpan="5" Height="8" Margin="0,10,12,0" Minimum="0" Maximum="100" Value="0"/>
                <TextBlock x:Name="ProgressText" Grid.Row="2" Grid.Column="5" Text="" Margin="0,7,0,0" VerticalAlignment="Center"/>
            </Grid>
        </Border>

        <Border Grid.Row="4" Background="White" CornerRadius="8" BorderBrush="#E2E6EA" BorderThickness="1" Margin="0,0,0,12">
            <DataGrid x:Name="PackageGrid" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Single" SelectionUnit="FullRow"
                      GridLinesVisibility="Horizontal" HeadersVisibility="Column" CanUserAddRows="False" CanUserDeleteRows="False"
                      BorderThickness="0" RowHeaderWidth="0" AlternatingRowBackground="#FAFAFB">
                <DataGrid.Columns>
                    <DataGridTextColumn Header="Recommended" Binding="{Binding Recommended}" Width="92"/>
                    <DataGridTextColumn Header="Version" Binding="{Binding Version}" Width="105"/>
                    <DataGridTextColumn Header="Architecture" Binding="{Binding Architecture}" Width="95"/>
                    <DataGridTextColumn Header="Offsets (days)" Binding="{Binding LastChangeOffsets}" Width="145"/>
                    <DataGridTextColumn Header="Channel" Binding="{Binding ReleaseChannel}" Width="105"/>
                    <DataGridTextColumn Header="Update ID" Binding="{Binding UpdateID}" Width="250"/>
                    <DataGridTextColumn Header="Package file" Binding="{Binding FileName}" Width="*" MinWidth="350"/>
                    
                </DataGrid.Columns>
            </DataGrid>
        </Border>

        <Border Grid.Row="5" Background="#111827" CornerRadius="8" Padding="12">
            <Grid>
                <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
                <TextBlock Text="Scan and download log" Foreground="White" FontWeight="SemiBold" Margin="0,0,0,6"/>
                <TextBox x:Name="LogBox" Grid.Row="1" Background="#111827" Foreground="#D1D5DB" BorderThickness="0"
                         FontFamily="Consolas" FontSize="12" IsReadOnly="True" TextWrapping="NoWrap"
                         VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
            </Grid>
        </Border>
    </Grid>
</Window>
'@

function Write-CPUiLog([string]$Message) {
    $script:LogBox.AppendText("[$(Get-Date -Format 'HH:mm:ss')] $Message`r`n")
    $script:LogBox.ScrollToEnd()
}

function Get-CPUiOptions {
    $marketText=$script:MarketBox.Text.Trim().ToUpperInvariant()
    if ($marketText -notmatch '^[A-Z]{2}$') { throw 'Enter a two-letter Store market.' }
    [pscustomobject]@{
        Architecture=[string]$script:ArchitectureBox.SelectedItem.Content
        Channel=[string]$script:ChannelBox.SelectedItem.Tag
        Market=$marketText
        OSVersion=(Get-CPOsVersion)
    }
}

function Update-CPUiButtons {
    $busy=($null -ne $script:UiWorker)
    foreach ($control in @($script:PublicQueryButton,$script:ArchitectureBox,$script:MarketBox,$script:ChannelBox,$script:VersionBox,$script:FolderBox,$script:BrowseButton,$script:PackageGrid,$script:DeploymentBox,$script:IncludeDependenciesBox,$script:ForceCloseBox,$script:DownloadMethodBox)) {
        $control.IsEnabled=-not $busy
    }
    $deploy=([string]$script:DeploymentBox.SelectedItem.Tag -in @('Install','Update'))
    if ($deploy) { $script:IncludeDependenciesBox.IsChecked=$true }
    $script:IncludeDependenciesBox.IsEnabled=(-not $busy -and -not $deploy)
    $script:ForceCloseBox.IsEnabled=(-not $busy -and $deploy)
    $hasRows=($null -ne $script:UiScan -and @($script:UiScan.Candidates).Count -gt 0)
    $hasSelection=($null -ne $script:PackageGrid.SelectedItem)
    $script:DownloadRecommendedButton.IsEnabled=(-not $busy -and $hasRows)
    $script:DownloadSelectedButton.IsEnabled=(-not $busy -and $hasRows -and $hasSelection)
    $script:CopyUrlButton.IsEnabled=(-not $busy -and $hasRows -and $hasSelection)
    $script:ExportJsonButton.IsEnabled=(-not $busy -and $hasRows)
    $script:OpenFolderButton.IsEnabled=-not $busy
}

function Show-CPUiError([string]$Message) {
    Write-CPUiLog $Message
    $script:StatusText.Text='Failed'
    [void][System.Windows.MessageBox]::Show($Message,'Company Portal Downloader','OK','Error')
}

function Get-CPUiScanOptions {
    if (-not $script:UiScan) { throw 'Run a reliable scan first.' }
    $options=Get-CPUiOptions
    foreach ($key in @('Architecture','Channel','Market','OSVersion')) {
        if ($options.$key -ne $script:UiScan.$key) { throw 'The scan settings have changed. Run a new reliable scan before downloading.' }
    }
    $options
}

function Start-CPUiWorker {
    param([string]$Action,[object[]]$Rows)
    if ($script:UiWorker) { return }
    try {
        $options=if ($Action -eq 'Scan') { Get-CPUiOptions } else { Get-CPUiScanOptions }
        $folder=Get-CPFullPath $script:FolderBox.Text
        $deployMode=[string]$script:DeploymentBox.SelectedItem.Tag
        if ($Action -eq 'Download' -and $deployMode -in @('Install','Update')) {
            $native=Get-CPNativeArchitecture
            if ($options.Architecture -ne $native) { throw "Select native architecture $native and run a new scan before installation." }
            if ($options.Channel -ne 'Retail') {
                $answer=[System.Windows.MessageBox]::Show('This Store channel can include prerelease packages. Install or update this package for the current user?','Company Portal deployment','YesNo','Warning')
                if ($answer -ne [System.Windows.MessageBoxResult]::Yes) { return }
            }
        }
        if ($Action -eq 'Scan') {
            $script:UiScan=$null
            $script:PackageGrid.ItemsSource=$null
            $script:ResolvedVersionText.Text='Scanning...'
            $script:SourceText.Text='Microsoft Store metadata'
        }
        $script:UiWorker=[PowerShell]::Create()
        $cmd=$script:UiWorker.AddCommand($script:SelfPath)
        [void]$cmd.AddParameter('InternalAction',$Action)
        [void]$cmd.AddParameter('Architecture',$options.Architecture)
        [void]$cmd.AddParameter('Channel',$options.Channel)
        [void]$cmd.AddParameter('Market',$options.Market)
        [void]$cmd.AddParameter('OSVersion',$options.OSVersion)
        [void]$cmd.AddParameter('DownloadFolder',$folder)
        [void]$cmd.AddParameter('AllowPartialScan',[bool]$AllowPartialScan)
        [void]$cmd.AddParameter('Force',[bool]$Force)
        [void]$cmd.AddParameter('DownloadMethod',[string]$script:DownloadMethodBox.SelectedItem.Tag)
        [void]$cmd.AddParameter('DownloadTimeoutSec',$DownloadTimeoutSec)
        if ($Rows) { [void]$cmd.AddParameter('InternalRows',[object[]]$Rows) }
        if ($Action -eq 'Download') {
            [void]$cmd.AddParameter('InternalDependencyRows',[object[]]@($script:UiScan.DependencyCandidates))
            [void]$cmd.AddParameter('IncludeDependencies',[bool]$script:IncludeDependenciesBox.IsChecked)
            [void]$cmd.AddParameter('Install',($deployMode -eq 'Install'))
            [void]$cmd.AddParameter('Update',($deployMode -eq 'Update'))
            [void]$cmd.AddParameter('ForceClose',[bool]$script:ForceCloseBox.IsChecked)
        }
        $script:UiAction=$Action
        $script:UiProgressCount=0
        $script:UiLastStatus=''
        $script:UiAsync=$script:UiWorker.BeginInvoke()
        $script:ProgressBar.Value=0
        $script:ProgressBar.IsIndeterminate=$true
        $script:ProgressText.Text=''
        $script:StatusText.Text="$Action in progress..."
        Write-CPUiLog "Starting $Action | $($options.Architecture) | $($options.Channel) | $($options.Market) | $($options.OSVersion)"
        Update-CPUiButtons
        $script:UiTimer.Start()
    } catch {
        if ($script:UiWorker) { $script:UiWorker.Dispose() }
        $script:UiWorker=$null; $script:UiAsync=$null
        Update-CPUiButtons
        Show-CPUiError $_.Exception.Message
    }
}

function Complete-CPUiWorker {
    $script:UiTimer.Stop()
    try {
        $output=@($script:UiWorker.EndInvoke($script:UiAsync))
        if ($script:UiWorker.Streams.Error.Count -gt 0) { throw (($script:UiWorker.Streams.Error | ForEach-Object {$_.ToString()}) -join "`n") }
        foreach ($warning in $script:UiWorker.Streams.Warning) { Write-CPUiLog "WARNING: $($warning.Message)" }
        if ($output.Count -eq 0) { throw 'The operation returned no result.' }
        $result=$output[0]
        switch ($script:UiAction) {
            'Scan' {
                $script:UiScan=$result
                $script:PackageGrid.ItemsSource=[object[]]@($result.Candidates)
                $wanted=[string]$script:VersionBox.Text
                $script:VersionBox.Items.Clear()
                [void]$script:VersionBox.Items.Add('Latest')
                foreach ($v in @($result.ObservedVersions)) { [void]$script:VersionBox.Items.Add([string]$v) }
                $script:VersionBox.Text=if ($wanted -in $result.ObservedVersions) { $wanted } else { 'Latest' }
                $script:PackageGrid.SelectedIndex=0
                $script:ResolvedVersionText.Text=[string]$result.LatestVersion
                $script:SourceText.Text="$($result.SuccessfulProbes)/$($result.TotalProbes) probes"
                $script:StatusText.Text=if ($result.IsComplete) { 'Scan complete' } else { 'Incomplete scan' }
                Write-CPUiLog "Latest observed: $($result.LatestVersion). Versions: $($result.ObservedVersions -join ', ')."
                foreach ($row in @($result.Candidates)) { Write-CPUiLog "$($row.Version) | $($row.Architecture) | $($row.ReleaseChannel) | offsets $($row.LastChangeOffsets) | $($row.UpdateID)" }
                foreach ($failure in @($result.Failures)) { Write-CPUiLog "FAILED PROBE: $failure" }
            }
            'Download' {
                $script:StatusText.Text=$result.Status
                $script:ResolvedVersionText.Text=[string]$result.Version
                Write-CPUiLog "$($result.Status): $($result.FilePath)"
                Write-CPUiLog "$($result.DigestAlgorithm) FileDigest and package manifest verified."
                Write-CPUiLog "Dependencies: $($result.DependencyStatus)"
                foreach ($dep in @($result.Dependencies)) { Write-CPUiLog "$($dep.Name) $($dep.PayloadVersion) | $($dep.Architecture) | $($dep.Status) | $($dep.FilePath)" }
                if ($result.Deployment) {
                    $script:StatusText.Text=$result.InstallStatus
                    $script:InstalledVersionText.Text=if ($result.Deployment.InstalledVersion) {$result.Deployment.InstalledVersion} else {'Not installed for user'}
                    Write-CPUiLog "Deployment: $($result.InstallStatus) | previous $($result.Deployment.PreviousVersion) | installed $($result.Deployment.InstalledVersion)"
                }
            }
            'Resolve' {
                [System.Windows.Clipboard]::SetText([string]$result.Url)
                $script:StatusText.Text='Fresh Microsoft CDN URL copied'
                Write-CPUiLog 'Copied a fresh digest-matched URL. The URL can expire.'
            }
        }
        $script:ProgressBar.Value=100
    } catch {
        $script:ProgressBar.Value=0
        if ($script:UiAction -eq 'Scan') { $script:ResolvedVersionText.Text='Scan failed' }
        Show-CPUiError $_.Exception.Message
    } finally {
        $script:ProgressBar.IsIndeterminate=$false
        $script:ProgressText.Text=''
        if ($script:UiWorker) { $script:UiWorker.Dispose() }
        $script:UiWorker=$null; $script:UiAsync=$null
        Update-CPUiButtons
    }
}

function Show-CPWindow {
    param([string]$Folder)
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
        throw 'The WPF UI requires STA. Launch the script with powershell.exe -STA or pwsh.exe -STA.'
    }
    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase
    Add-Type -AssemblyName System.Windows.Forms
    $reader=New-Object System.Xml.XmlNodeReader ([xml]$script:Xaml)
    try { $script:Window=[Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Dispose() }
    foreach ($name in @('ProductIdBox','ArchitectureBox','MarketBox','VersionBox','ChannelBox','FolderBox','BrowseButton','PublicQueryButton','InstalledVersionText','ResolvedVersionText','SourceText','DownloadRecommendedButton','DownloadSelectedButton','IncludeDependenciesBox','DeploymentBox','ForceCloseBox','DownloadMethodBox','CopyUrlButton','ExportJsonButton','OpenFolderButton','StatusText','ProgressBar','ProgressText','PackageGrid','LogBox')) {
        $control=$script:Window.FindName($name)
        if (-not $control) { throw "UI control $name was not found." }
        Set-Variable -Name $name -Value $control -Scope Script
    }
    $script:UiWorker=$null; $script:UiAsync=$null; $script:UiScan=$null
    $script:FolderBox.Text=$Folder
    $script:MarketBox.Text=$Market
    $script:VersionBox.Text=$Version
    $script:IncludeDependenciesBox.IsChecked=if ($script:CPDependencySwitchSpecified) {[bool]$IncludeDependencies} else {$true}
    # The UI defaults to including dependencies. Explicit download mode remains optional.
    $script:DeploymentBox.SelectedIndex=if ($Install) {1} elseif ($Update) {2} else {0}
    $script:ForceCloseBox.IsChecked=[bool]$ForceClose
    foreach ($item in $script:DownloadMethodBox.Items) { if ([string]$item.Tag -eq $DownloadMethod) { $script:DownloadMethodBox.SelectedItem=$item; break } }
    foreach ($item in $script:ArchitectureBox.Items) { if ([string]$item.Content -eq $Architecture) { $script:ArchitectureBox.SelectedItem=$item; break } }
    foreach ($item in $script:ChannelBox.Items) { if ([string]$item.Tag -eq $Channel) { $script:ChannelBox.SelectedItem=$item; break } }
    try {
        Initialize-CPAppx
        $installed=Get-CPInstalled
        $script:InstalledVersionText.Text=if ($installed) { [string]$installed.Version } else { 'Not installed for user' }
    } catch { $script:InstalledVersionText.Text='Unknown' }
    $script:UiTimer=New-Object Windows.Threading.DispatcherTimer
    $script:UiTimer.Interval=[TimeSpan]::FromMilliseconds(250)
    $script:UiTimer.Add_Tick({
        if (-not $script:UiWorker) { return }
        $records=$script:UiWorker.Streams.Progress
        while ($script:UiProgressCount -lt $records.Count) {
            $record=$records[$script:UiProgressCount]; $script:UiProgressCount++
            if ($record.RecordType -eq [System.Management.Automation.ProgressRecordType]::Completed) { continue }
            if ($record.PercentComplete -ge 0) {
                $script:ProgressBar.IsIndeterminate=$false
                $script:ProgressBar.Value=$record.PercentComplete
                $script:ProgressText.Text="$($record.PercentComplete)%"
            } else { $script:ProgressBar.IsIndeterminate=$true; $script:ProgressText.Text='' }
            if ($record.StatusDescription -and $record.StatusDescription -ne $script:UiLastStatus) {
                $script:UiLastStatus=$record.StatusDescription
                $script:StatusText.Text=$record.StatusDescription
                Write-CPUiLog $record.StatusDescription
            }
        }
        if ($script:UiAsync -and $script:UiAsync.IsCompleted) { Complete-CPUiWorker }
    })
    $script:DeploymentBox.Add_SelectionChanged({ Update-CPUiButtons })
    $script:PublicQueryButton.Add_Click({ Start-CPUiWorker -Action 'Scan' })
    $script:DownloadRecommendedButton.Add_Click({
        try {
            $wanted=$script:VersionBox.Text.Trim()
            if (-not $wanted) { $wanted='Latest' }
            $rows=@(Select-CPTarget -Candidates $script:UiScan.Candidates -RequestedVersion $wanted)
            Start-CPUiWorker -Action 'Download' -Rows $rows
        } catch { Show-CPUiError $_.Exception.Message }
    })
    $script:DownloadSelectedButton.Add_Click({ if ($script:PackageGrid.SelectedItem) { Start-CPUiWorker -Action 'Download' -Rows @($script:PackageGrid.SelectedItem) } })
    $script:CopyUrlButton.Add_Click({ if ($script:PackageGrid.SelectedItem) { Start-CPUiWorker -Action 'Resolve' -Rows @($script:PackageGrid.SelectedItem) } })
    $script:PackageGrid.Add_SelectionChanged({ Update-CPUiButtons })
    $script:BrowseButton.Add_Click({
        $dialog=New-Object System.Windows.Forms.FolderBrowserDialog
        try {
            $dialog.Description='Choose a Company Portal download folder'
            $dialog.ShowNewFolderButton=$true
            if (Test-Path -LiteralPath $script:FolderBox.Text -PathType Container) { $dialog.SelectedPath=$script:FolderBox.Text }
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $script:FolderBox.Text=$dialog.SelectedPath }
        } finally { $dialog.Dispose() }
    })
    $script:OpenFolderButton.Add_Click({
        try {
            $folderPath=Get-CPFullPath $script:FolderBox.Text
            [void][IO.Directory]::CreateDirectory($folderPath)
            Start-Process explorer.exe -ArgumentList ('"'+$folderPath+'"')
        } catch { Show-CPUiError $_.Exception.Message }
    })
    $script:ExportJsonButton.Add_Click({
        try {
            $folderPath=Get-CPFullPath $script:FolderBox.Text
            [void][IO.Directory]::CreateDirectory($folderPath)
            $path=Join-Path $folderPath ('CompanyPortalMapping_'+(Get-Date -Format 'yyyyMMdd_HHmmss')+'.json')
            $script:UiScan | ConvertTo-Json -Depth 10 | Set-Content -LiteralPath $path -Encoding UTF8
            Write-CPUiLog "Mapping exported: $path"
        } catch { Show-CPUiError $_.Exception.Message }
    })
    $script:Window.Add_Closing({
        param($sender,$eventArgs)
        if ($script:UiWorker) {
            # Keep the UI open until validation and temporary file cleanup finish.
            $eventArgs.Cancel=$true
            $script:StatusText.Text='An operation is still running.'
        }
    })
    Update-CPUiButtons
    Write-CPUiLog 'Ready. Reliable scan uses nine deterministic lastChange offsets per Store channel and device profile.'
    if ($Channel -eq 'All') { Write-CPUiLog 'All channels includes prerelease builds. Select Retail for production packages only.' }
    [void]$script:Window.ShowDialog()
    $script:UiTimer.Stop()
}

# Entry point. UI workers execute this same script inside a runspace and return
# objects instead of terminating the process. The CLI does not load UI assemblies.
try {
    if ($PSVersionTable.PSEdition -eq 'Desktop') {
        [Net.ServicePointManager]::SecurityProtocol=[Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    }
    $script:CPDependencySwitchSpecified=$PSBoundParameters.ContainsKey('IncludeDependencies')
    if ($Install -and $Update) { throw 'Use -Install or -Update, not both.' }
    if ($CheckOnly -and ($Install -or $Update)) { throw 'CheckOnly cannot be combined with installation.' }
    if (-not $InternalAction -and ($Install -or $Update)) {
        if (-not $PSBoundParameters.ContainsKey('Channel')) { $Channel='Retail' }
        if (-not $PSBoundParameters.ContainsKey('Architecture')) { $Architecture=Get-CPNativeArchitecture }
    }
    $folderPath=Get-CPFullPath $DownloadFolder
    $build=Get-CPOsVersion
    if ($InternalAction) {
        switch ($InternalAction) {
            'Scan' { Invoke-CPScan -TargetArchitecture $Architecture -StoreMarket $Market -StoreChannel $Channel -Build $build -PartialAllowed ([bool]$AllowPartialScan) }
            'Download' { Invoke-CPDownloadAction -Folder $folderPath -Candidates $InternalRows -DependencyPool $InternalDependencyRows -TargetArchitecture $Architecture -Redownload ([bool]$Force) -WithDependencies ([bool]$IncludeDependencies) -DoInstall ([bool]$Install) -UpdateOnly ([bool]$Update) -CloseApp ([bool]$ForceClose) }
            'Resolve' { [pscustomobject]@{Url=(@(Get-CPFileLocations -Candidate $InternalRows[0])[0])} }
        }
        return
    }
    if ($UI -and ($Download -or $CheckOnly)) { throw 'Use -UI or an unattended mode, not both.' }
    if ($Download -and $CheckOnly) { throw 'Use -Download or -CheckOnly, not both.' }
    if ($UI -or (-not $Download -and -not $CheckOnly -and -not $Install -and -not $Update -and -not $PSBoundParameters.ContainsKey('DownloadFolder'))) {
        Show-CPWindow -Folder $folderPath
        exit 0
    }
    if ($Install -or $Update) {
        Assert-CPInstallContext $Architecture
        if ($Channel -ne 'Retail') { Write-Warning 'Installation from a non-Retail or All channel can install prerelease Company Portal builds.' }
    }
    $scan=Invoke-CPScan -TargetArchitecture $Architecture -StoreMarket $Market -StoreChannel $Channel -Build $build -PartialAllowed ([bool]$AllowPartialScan)
    $target=@(Select-CPTarget -Candidates $scan.Candidates -RequestedVersion $Version)
    $result=Invoke-CPDownloadAction -Folder $folderPath -Candidates $target -DependencyPool $scan.DependencyCandidates -TargetArchitecture $Architecture -Redownload ([bool]$Force) -OnlyCheck ([bool]$CheckOnly) -WithDependencies ([bool]$IncludeDependencies) -DoInstall ([bool]$Install) -UpdateOnly ([bool]$Update) -CloseApp ([bool]$ForceClose)
    $result | Add-Member -NotePropertyName ScanComplete -NotePropertyValue $scan.IsComplete
    $result | Add-Member -NotePropertyName SuccessfulProbes -NotePropertyValue $scan.SuccessfulProbes
    $result | Add-Member -NotePropertyName TotalProbes -NotePropertyValue $scan.TotalProbes
    $result | Add-Member -NotePropertyName ObservedVersions -NotePropertyValue $scan.ObservedVersions
    $result | Add-Member -NotePropertyName StoreChannel -NotePropertyValue $scan.Channel
    $result | Add-Member -NotePropertyName StoreMarket -NotePropertyValue $scan.Market
    $result | Add-Member -NotePropertyName OSVersion -NotePropertyValue $scan.OSVersion
    $result
    if ($result.Status -eq 'UpdateAvailable') { exit 10 }
    exit 0
} catch {
    if ($InternalAction) { throw }
    Write-Error -Message $_.Exception.Message -ErrorAction Continue
    exit 1
}
