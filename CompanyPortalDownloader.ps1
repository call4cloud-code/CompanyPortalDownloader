<#
.SYNOPSIS
    Company Portal Downloader 7.0.0. Browse the Microsoft Store or automate a Retail download.
.DESCRIPTION
    Launch without arguments or with -UI to open the Windows interface.
    The window scans automatically. You decide whether to download, install or update.
    Use -Download, -DownloadFolder, -ListVersions or -CheckOnly for automation.

    Latest compares FE3 acquisition, FE3 update, SFS and the Microsoft catalogs.
    Every operation runs a fresh lookup. A selected version must still be offered.
    A failed download never changes the target to an older version.
    Defaults to NL, Retail and the native Windows architecture.

    -Install installs or updates for the current Windows user. -Update only updates
    an existing registration. Both include required dependencies. No downgrades.
    -CheckOnly checks for a verified matching bundle in the destination.
    -IncludeDependencies with -CheckOnly checks the saved frameworks too.
    -Force downloads again. -RequireComplete rejects an incomplete scan.
    -CurrentOSOnly excludes the additional Windows 11 Retail baseline.
    -HttpsOnly restricts file transfers to HTTPS and disables WinGet fallback.
    In Auto mode Windows curl.exe is tried before HttpClient. Original HTTP links
    require a SHA256 supplied through Microsoft's HTTPS metadata.
    -SecurityInfo reports local PowerShell settings without changing them.
.EXAMPLE
    .\CompanyPortalDownloader.ps1 -UI
.EXAMPLE
    .\CompanyPortalDownloader.ps1 -Download -DownloadFolder C:\Temp\CompanyPortal -IncludeDependencies -Verbose
.EXAMPLE
    .\CompanyPortalDownloader.ps1 -ListVersions
.EXAMPLE
    .\CompanyPortalDownloader.ps1 -Update -DownloadFolder C:\Temp\CompanyPortal
#>

#requires -Version 5.1
[CmdletBinding()]
param(
    [Alias('Destination','OutputFolder')][ValidateNotNullOrEmpty()][string]$DownloadFolder,
    [switch]$UI,
    [switch]$Download,
    [switch]$ListVersions,
    [switch]$CheckOnly,
    [Alias('InstallOrUpdate')][switch]$Install,
    [switch]$Update,
    [switch]$ForceClose,
    [switch]$SecurityInfo,
    [ValidatePattern('^(Latest|[0-9]{1,5}(?:\.[0-9]{1,5}){3})$')][string]$Version='Latest',
    [ValidateSet('x64','x86','arm64')][string]$Architecture,
    [ValidateSet('Retail')][string]$Channel='Retail',
    [ValidatePattern('^[A-Za-z]{2}$')][string]$Market='NL',
    [ValidatePattern('^10\.0\.\d{1,5}\.\d{1,5}$')][string]$OSVersion,
    [switch]$IncludeDependencies,
    [switch]$RequireComplete,
    [switch]$CurrentOSOnly,
    [switch]$Force,
    [ValidateSet('Auto','Curl','HttpClient')][string]$DownloadMethod='Auto',
    [switch]$HttpsOnly,
    [ValidateRange(30,3600)][int]$DownloadTimeoutSec=900
)

$script:SelfPath=$PSCommandPath
$script:Release='7.0.0'
$ErrorActionPreference = 'Stop'
$script:ProductId = '9WZDNCRFJ3PZ'
$script:PackageName = 'Microsoft.CompanyPortal'
$script:PackageFamily = 'Microsoft.CompanyPortal_8wekyb3d8bbwe'
$script:Extensions = @('.appx','.appxbundle','.msix','.msixbundle')
$script:CookieURL = 'https://fe3.delivery.mp.microsoft.com/ClientWebService/client.asmx'
$script:SoapHeaders = @{ 'Content-Type' = 'application/soap+xml; charset=utf-8' }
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
				<Expiration>{CookieExpiration}</Expiration>
				<EncryptedData>{CookieValue}</EncryptedData>
			</cookie>
			<parameters>
				<ExpressQuery>false</ExpressQuery>
				<InstalledNonLeafUpdateIDs>
                    <int>1</int><int>2</int><int>3</int><int>11</int><int>19</int><int>544</int><int>549</int>
                    <int>2359974</int><int>2359977</int><int>5169044</int><int>8788830</int><int>23110993</int><int>23110994</int><int>54341900</int>
                    <int>54343656</int><int>59830006</int><int>59830007</int><int>59830008</int><int>60484010</int><int>62450018</int><int>62450019</int>
                    <int>62450020</int><int>66027979</int><int>66053150</int><int>97657898</int><int>98822896</int><int>98959022</int><int>98959023</int>
                    <int>98959024</int><int>98959025</int><int>98959026</int><int>104433538</int><int>104900364</int><int>105489019</int><int>117765322</int>
                    <int>129905029</int><int>130040031</int><int>132387090</int><int>132393049</int><int>133399034</int><int>138537048</int><int>140377312</int>
                    <int>143747671</int><int>158941041</int><int>158941042</int><int>158941043</int><int>158941044</int><int>159123858</int><int>159130928</int>
                    <int>164836897</int><int>164847386</int><int>164848327</int><int>164852241</int><int>164852246</int><int>164852252</int><int>164852253</int>
				</InstalledNonLeafUpdateIDs>
				<OtherCachedUpdateIDs>
                    <int>10</int><int>17</int><int>2359977</int><int>5143990</int><int>5169043</int><int>5169047</int><int>8806526</int>
                    <int>9125350</int><int>9154769</int><int>10809856</int><int>23110995</int><int>23110996</int><int>23110999</int><int>23111000</int>
                    <int>23111001</int><int>23111002</int><int>23111003</int><int>23111004</int><int>24513870</int><int>28880263</int><int>30077688</int>
                    <int>30486944</int><int>30526991</int><int>30528442</int><int>30530496</int><int>30530501</int><int>30530504</int><int>30530962</int>
                    <int>30535326</int><int>30536242</int><int>30539913</int><int>30545142</int><int>30545145</int><int>30545488</int><int>30546212</int>
                    <int>30547779</int><int>30548797</int><int>30548860</int><int>30549262</int><int>30551160</int><int>30551161</int><int>30551164</int>
                    <int>30553016</int><int>30553744</int><int>30554014</int><int>30559008</int><int>30559011</int><int>30560006</int><int>30560011</int>
                    <int>30561006</int><int>30563261</int><int>30565215</int><int>30578059</int><int>30664998</int><int>30677904</int><int>30681618</int>
                    <int>30682195</int><int>30685055</int><int>30702579</int><int>30708772</int><int>30709591</int><int>30711304</int><int>30715418</int>
                    <int>30720106</int><int>30720273</int><int>30732075</int><int>30866952</int><int>30866964</int><int>30870749</int><int>30877852</int>
                    <int>30878437</int><int>30890151</int><int>30892149</int><int>30990917</int><int>31049444</int><int>31190936</int><int>31196961</int>
                    <int>31197811</int><int>31198836</int><int>31202713</int><int>31203522</int><int>31205442</int><int>31205557</int><int>31207585</int>
                    <int>31208440</int><int>31208451</int><int>31209591</int><int>31210536</int><int>31211625</int><int>31212713</int><int>31213588</int>
                    <int>31218518</int><int>31219420</int><int>31220279</int><int>31220302</int><int>31222086</int><int>31227080</int><int>31229030</int>
                    <int>31238236</int><int>31254198</int><int>31258008</int><int>36436779</int><int>36437850</int><int>36464012</int><int>41916569</int>
                    <int>47249982</int><int>47283134</int><int>58577027</int><int>58578040</int><int>58578041</int><int>58628920</int><int>59107045</int>
                    <int>59125697</int><int>59142249</int><int>60466586</int><int>60478936</int><int>66450441</int><int>66467021</int><int>66479051</int>
                    <int>75202978</int><int>77436021</int><int>77449129</int><int>85159569</int><int>90199702</int><int>90212090</int><int>96911147</int>
                    <int>97110308</int><int>98528428</int><int>98665206</int><int>98837995</int><int>98842922</int><int>98842977</int><int>98846632</int>
                    <int>98866485</int><int>98874250</int><int>98879075</int><int>98904649</int><int>98918872</int><int>98945691</int><int>98959458</int>
                    <int>98984707</int><int>100220125</int><int>100238731</int><int>100662329</int><int>100795834</int><int>100862457</int><int>103124811</int>
                    <int>103348671</int><int>104369981</int><int>104372472</int><int>104385324</int><int>104465831</int><int>104465834</int><int>104467697</int>
                    <int>104473368</int><int>104482267</int><int>104505005</int><int>104523840</int><int>104550085</int><int>104558084</int><int>104659441</int>
                    <int>104659675</int><int>104664678</int><int>104668274</int><int>104671092</int><int>104673242</int><int>104674239</int><int>104679268</int>
                    <int>104686047</int><int>104698649</int><int>104751469</int><int>104752478</int><int>104755145</int><int>104761158</int><int>104762266</int>
                    <int>104786484</int><int>104853747</int><int>104873258</int><int>104983051</int><int>105063056</int><int>105116588</int><int>105178523</int>
                    <int>105318602</int><int>105362613</int><int>105364552</int><int>105368563</int><int>105369591</int><int>105370746</int><int>105373503</int>
                    <int>105373615</int><int>105376634</int><int>105377546</int><int>105378752</int><int>105379574</int><int>105381626</int><int>105382587</int>
                    <int>105425313</int><int>105495146</int><int>105862607</int><int>105939029</int><int>105995585</int><int>106017178</int><int>106129726</int>
                    <int>106768485</int><int>107825194</int><int>111906429</int><int>115121473</int><int>115578654</int><int>116630363</int><int>117835105</int>
                    <int>117850671</int><int>118638500</int><int>118662027</int><int>118872681</int><int>118873829</int><int>118879289</int><int>118889092</int>
                    <int>119501720</int><int>119551648</int><int>119569538</int><int>119640702</int><int>119667998</int><int>119674103</int><int>119697201</int>
                    <int>119706266</int><int>119744627</int><int>119773746</int><int>120072697</int><int>120144309</int><int>120214154</int><int>120357027</int>
                    <int>120392612</int><int>120399120</int><int>120553945</int><int>120783545</int><int>120797092</int><int>120881676</int><int>120889689</int>
                    <int>120999554</int><int>121168608</int><int>121268830</int><int>121341838</int><int>121729951</int><int>121803677</int><int>122165810</int>
                    <int>125408034</int><int>127293130</int><int>127566683</int><int>127762067</int><int>127861893</int><int>128571722</int><int>128647535</int>
                    <int>128698922</int><int>128701748</int><int>128771507</int><int>129037212</int><int>129079800</int><int>129175415</int><int>129317272</int>
                    <int>129319665</int><int>129365668</int><int>129378095</int><int>129424803</int><int>129590730</int><int>129603714</int><int>129625954</int>
                    <int>129692391</int><int>129714980</int><int>129721097</int><int>129886397</int><int>129968371</int><int>129972243</int><int>130009862</int>
                    <int>130033651</int><int>130040030</int><int>130040032</int><int>130040033</int><int>130091954</int><int>130100640</int><int>130131267</int>
                    <int>130131921</int><int>130144837</int><int>130171030</int><int>130172071</int><int>130197218</int><int>130212435</int><int>130291076</int>
                    <int>130402427</int><int>130405166</int><int>130676169</int><int>130698471</int><int>130713390</int><int>130785217</int><int>131396908</int>
                    <int>131455115</int><int>131682095</int><int>131689473</int><int>131701956</int><int>132142800</int><int>132525441</int><int>132765492</int>
                    <int>132801275</int><int>133399034</int><int>134522926</int><int>134524022</int><int>134528994</int><int>134532942</int><int>134536993</int>
                    <int>134538001</int><int>134547533</int><int>134549216</int><int>134549317</int><int>134550159</int><int>134550214</int><int>134550232</int>
                    <int>134551154</int><int>134551207</int><int>134551390</int><int>134553171</int><int>134553237</int><int>134554199</int><int>134554227</int>
                    <int>134555229</int><int>134555240</int><int>134556118</int><int>134557078</int><int>134560099</int><int>134560287</int><int>134562084</int>
                    <int>134562180</int><int>134563287</int><int>134565083</int><int>134566130</int><int>134568111</int><int>134624737</int><int>134666461</int>
                    <int>134672998</int><int>134684008</int><int>134916523</int><int>135100527</int><int>135219410</int><int>135222083</int><int>135306997</int>
                    <int>135463054</int><int>135779456</int><int>135812968</int><int>136097030</int><int>136131333</int><int>136146907</int><int>136157556</int>
                    <int>136320962</int><int>136450641</int><int>136466000</int><int>136745792</int><int>136761546</int><int>136840245</int><int>138160034</int>
                    <int>138181244</int><int>138210071</int><int>138210107</int><int>138232200</int><int>138237088</int><int>138277547</int><int>138287133</int>
                    <int>138306991</int><int>138324625</int><int>138341916</int><int>138372035</int><int>138372036</int><int>138375118</int><int>138378071</int>
                    <int>138380128</int><int>138380194</int><int>138534411</int><int>138618294</int><int>138931764</int><int>139536037</int><int>139536038</int>
                    <int>139536039</int><int>139536040</int><int>140367832</int><int>140406050</int><int>140421668</int><int>140422973</int><int>140423713</int>
                    <int>140436348</int><int>140483470</int><int>140615715</int><int>140802803</int><int>140896470</int><int>141189437</int><int>141192744</int>
                    <int>141382548</int><int>141461680</int><int>141624996</int><int>141627135</int><int>141659139</int><int>141872038</int><int>141993721</int>
                    <int>142006413</int><int>142045136</int><int>142095667</int><int>142227273</int><int>142250480</int><int>142518788</int><int>142544931</int>
                    <int>142546314</int><int>142555433</int><int>142653044</int><int>143191852</int><int>143258496</int><int>143299722</int><int>143331253</int>
                    <int>143432462</int><int>143632431</int><int>143695326</int><int>144219522</int><int>144590916</int><int>145410436</int><int>146720405</int>
                    <int>150810438</int><int>151258773</int><int>151315554</int><int>151400090</int><int>151429441</int><int>151439617</int><int>151453617</int>
                    <int>151466296</int><int>151511132</int><int>151636561</int><int>151823192</int><int>151827116</int><int>151850642</int><int>152016572</int>
                    <int>153111675</int><int>153114652</int><int>153123147</int><int>153267108</int><int>153389799</int><int>153395366</int><int>153718608</int>
                    <int>154171028</int><int>154315227</int><int>154559688</int><int>154978771</int><int>154979742</int><int>154985773</int><int>154989370</int>
                    <int>155044852</int><int>155065458</int><int>155578573</int><int>156403304</int><int>159085959</int><int>159776047</int><int>159816630</int>
                    <int>160733048</int><int>160733049</int><int>160733050</int><int>160733051</int><int>160733056</int><int>164824922</int><int>164824924</int>
                    <int>164824926</int><int>164824930</int><int>164831646</int><int>164831647</int><int>164831648</int><int>164831650</int><int>164835050</int>
                    <int>164835051</int><int>164835052</int><int>164835056</int><int>164835057</int><int>164835059</int><int>164836898</int><int>164836899</int>
                    <int>164836900</int><int>164845333</int><int>164845334</int><int>164845336</int><int>164845337</int><int>164845341</int><int>164845342</int>
                    <int>164845345</int><int>164845346</int><int>164845349</int><int>164845350</int><int>164845353</int><int>164845355</int><int>164845358</int>
                    <int>164845361</int><int>164845364</int><int>164847387</int><int>164847388</int><int>164847389</int><int>164847390</int><int>164848328</int>
                    <int>164848329</int><int>164848330</int><int>164849448</int><int>164849449</int><int>164849451</int><int>164849452</int><int>164849454</int>
                    <int>164849455</int><int>164849457</int><int>164849461</int><int>164850219</int><int>164850220</int><int>164850222</int><int>164850223</int>
                    <int>164850224</int><int>164850226</int><int>164850227</int><int>164850228</int><int>164850229</int><int>164850231</int><int>164850236</int>
                    <int>164850237</int><int>164850240</int><int>164850242</int><int>164850243</int><int>164852242</int><int>164852243</int><int>164852244</int>
                    <int>164852247</int><int>164852248</int><int>164852249</int><int>164852250</int><int>164852251</int><int>164852254</int><int>164852256</int>
                    <int>164852257</int><int>164852258</int><int>164852259</int><int>164852260</int><int>164852261</int><int>164852262</int><int>164853061</int>
                    <int>164853063</int><int>164853071</int><int>164853072</int><int>164853075</int><int>168118980</int><int>168118981</int><int>168118983</int>
                    <int>168118984</int><int>168180375</int><int>168180376</int><int>168180378</int><int>168180379</int><int>168270830</int><int>168270831</int>
                    <int>168270833</int><int>168270834</int><int>168270835</int>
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
    param([string]$Profile,[string]$Ring,[string]$Build,[string]$Mode)
    $arch=switch ($Profile) { x64 { 'AMD64' }; x86 { 'X86' }; arm64 { 'ARM64' } }
    $locale=$script:Locale
    if ($Mode -eq 'Acquisition') {
        return "E:BranchReadinessLevel=CB&CurrentBranch=Retail&OEMModel=&FlightRing=Retail&AttrDataVer=130&InstallLanguage=$locale&OSUILocale=$locale&InstallationType=Client&FlightingBranchName=&App=WU_STORE&OSArchitecture=$arch&OSVersion=$Build&DeviceFamily=Windows.Desktop"
    }
    # Keep the original Retail update profile as an independent comparison.
    "BranchReadinessLevel=CB;CurrentBranch=ge_release;OEMModel=Virtual Machine;FlightRing=Retail;AttrDataVer=21;SystemManufacturer=Microsoft Corporation;InstallLanguage=$locale;OSUILocale=$locale;InstallationType=Client;FlightingBranchName=;FirmwareVersion=Hyper-V UEFI Release v2.5;SystemProductName=Virtual Machine;OSSkuId=48;App=WU_STORE;OEMName_Uncleaned=Microsoft Corporation;AppVer=$Build;OSArchitecture=$arch;SystemSKU=None;UpdateManagementGroup=2;IsFlightingEnabled=0;IsDeviceRetailDemo=0;TelemetryLevel=3;OSVersion=$Build;DeviceFamily=Windows.Desktop;"
}

# Use a fresh Store acquisition query in addition to the v6 update query.
# The list below contains Windows Update parent IDs. No Company Portal build,
# file digest, update ID or link is pinned. Empty cache for a new acquisition.
$script:AcquireXML=$script:WUIDReqXML -replace '(?s)<OtherCachedUpdateIDs>.*?</OtherCachedUpdateIDs>','<OtherCachedUpdateIDs/>'
$parentIds=1,2,3,11,19,2359974,5169044,8788830,23110993,23110995,59830006,59830007,59830008,60484010,62450018,62450019,62450020,104433538,104900364,105489019,117765322,129905029,130040031,132387090,132393049,133399034,138537048
$parents='<InstalledNonLeafUpdateIDs><int>'+($parentIds -join '</int><int>')+'</int></InstalledNonLeafUpdateIDs>'
$script:AcquireXML=$script:AcquireXML -replace '(?s)<InstalledNonLeafUpdateIDs>.*?</InstalledNonLeafUpdateIDs>',$parents
$script:AcquireXML=$script:AcquireXML.Replace('Interactive=1;IsSeeker=0;','{Caller}')
$script:AcquireXML=$script:AcquireXML.Replace('{ReleaseType}','<User />')

function Expand-CPTemplate([string]$Template,[hashtable]$Values) {
    foreach ($key in $Values.Keys) {
        # Values are inserted as XML text, not markup.
        $escaped = [Security.SecurityElement]::Escape([string]$Values[$key])
        $Template = $Template.Replace(('{' + $key + '}'), [string]$escaped)
    }
    $Template.Replace('{MessageId}', [guid]::NewGuid().ToString())
}

function Invoke-CPRest {
    param([string]$Uri,[string]$Method = 'Get',[string]$Body,[int]$Attempts = 2)
    $p = @{ Uri=$Uri; Method=$Method; MaximumRedirection=0; TimeoutSec=30; ErrorAction='Stop'; UseBasicParsing=$true }
    if ($Method -eq 'Post') { $p.Headers=$script:SoapHeaders; $p.Body=$Body }
    for ($i=1; $i -le $Attempts; $i++) {
        try {
            $response = Invoke-RestMethod @p
            if ($null -eq $response) { throw 'Empty response from Microsoft.' }
            return ,$response
        } catch {
            if ($i -eq $Attempts -or ($_.Exception.Response -and [int]$_.Exception.Response.StatusCode -in @(401,403,407,429))) { throw }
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

# Public Store metadata only. The package list is a comparison point, not a download offer.
# WinGet also prefers SKU 0015 when present. Do not request restricted catalogs.
# https://github.com/microsoft/winget-cli/blob/master/src/AppInstallerCommonCore/MSStoreDownload.cpp
function Get-CPRetailCatalog {
    param([ValidatePattern('^[a-zA-Z]{2}$')][string]$Market,[ValidateSet('x64','x86','arm64','All')][string]$TargetArchitecture,[version]$Build)
    $id=$script:ProductId
    $locale=[uri]::EscapeDataString($script:Locale)
    $urls=[ordered]@{
        DisplayCatalog="https://displaycatalog.mp.microsoft.com/v7.0/products/${id}?market=$Market&languages=$locale&deviceFamily=Windows.Desktop"
        StoreEdge="https://storeedgefd.dsx.mp.microsoft.com/v9.0/products/${id}?market=$Market&locale=$locale&deviceFamily=Windows.Desktop"
    }
    $packed=0L
    foreach ($n in @($Build.Major,$Build.Minor,$Build.Build,$Build.Revision)) { $packed=($packed -shl 16) -bor [long]$n }
    $status=@(); $products=@{}; $packages=@{}
    foreach ($source in $urls.Keys) {
        try {
            $reply=Invoke-RestMethod -Uri $urls[$source] -Method Get -UseBasicParsing -MaximumRedirection 0 -TimeoutSec 20 -ErrorAction Stop
            $display=($source -eq 'DisplayCatalog')
            if ($display) {
                $item=$reply.Product; $title=$item.LocalizedProperties[0].ProductTitle
                $skus=@($item.DisplaySkuAvailabilities | ForEach-Object { $_.Sku })
            } else {
                $item=$reply.Payload; $title=$item.Title; $skus=@($item.Skus)
            }
            if ($item.ProductId -ne $id) { throw 'Unexpected Store product.' }
            $found=@()
            foreach ($sku in $skus) {
                $data=if ($display) { $sku.Properties } else { $sku }
                $entries=@($data.FulfillmentData)
                foreach ($pkg in $data.Packages) {
                    if ($pkg.PackageFamilyName -ne $script:PackageFamily -or
                        $pkg.PackageFullName -notmatch '\AMicrosoft\.CompanyPortal_([0-9]{1,5}(?:\.[0-9]{1,5}){3})_(neutral|x64|x86|arm64)_(~?)_8wekyb3d8bbwe\z') { continue }
                    $version=$Matches[1]; $arch=$Matches[2].ToLowerInvariant(); $bundle=($Matches[3] -eq '~')
                    $ext='.'+([string]$pkg.PackageFormat).ToLowerInvariant()
                    if ($ext -notin @('.appxbundle','.msixbundle','.appx','.msix') -or $bundle -ne $ext.EndsWith('bundle')) { continue }
                    $cpus=@($pkg.Architectures | ForEach-Object { $_ -replace '^amd64$','x64' })
                    if ($TargetArchitecture -ne 'All' -and ($arch -notin @('neutral',$TargetArchitecture) -or
                        ($cpus.Count -and $TargetArchitecture -notin $cpus -and 'neutral' -notin $cpus))) { continue }
                    if ($pkg.PlatformDependencies -and !($pkg.PlatformDependencies | Where-Object {
                        $_.PlatformName -in @('Windows.Desktop','Windows.Universal') -and [long]$_.MinVersion -le $packed
                    })) { continue }
                    $entries+=$pkg.FulfillmentData
                    $digest=[string]$pkg.Hash
                    $algorithm=Get-CPDigestAlgorithm $digest
                    if (!$algorithm -or ($pkg.HashAlgorithm -and ($pkg.HashAlgorithm -replace '-','') -ne $algorithm)) { $algorithm=''; $digest='' }
                    $packages["$($pkg.PackageFullName)$ext|$digest"]=[pscustomobject]@{
                        Version=$version; Architecture=$arch; Extension=$ext; DigestAlgorithm=$algorithm; Digest=$digest
                        PackageFullName=$pkg.PackageFullName; MaxDownloadSize=[long]$pkg.MaxDownloadSizeInBytes
                    }
                }
                foreach ($entry in $entries) {
                    if (!$entry) { continue }
                    if ($entry -is [string]) { try { $entry=$entry | ConvertFrom-Json -ErrorAction Stop } catch { continue } }
                    $category=[guid]::Empty
                    if (($entry.ProductId -and $entry.ProductId -ne $id) -or $entry.PackageFamilyName -ne $script:PackageFamily -or
                        ![guid]::TryParseExact([string]$entry.WuCategoryId,'D',[ref]$category) -or $category -eq [guid]::Empty) { continue }
                    $key=$category.ToString()
                    $found+=$key
                    if (!$products.ContainsKey($key) -or ($sku.SkuId -eq '0015' -and $products[$key].SkuId -ne '0015')) {
                        $products[$key]=[pscustomobject]@{
                            WuCategoryId=$key; ProductId=$id; PackageFamilyName=$script:PackageFamily
                            ProductName=$title; SkuId=[string]$sku.SkuId; Catalog=$source
                        }
                    }
                }
            }
            $status+=if ($found.Count) { "$source OK" } else { "$source has no matching category" }
        } catch {
            $errorLabel=if ($_.Exception.Response) { "HTTP $([int]$_.Exception.Response.StatusCode)" } else { $_.Exception.GetType().Name }
            $status+="$source unavailable ($errorLabel)"
        }
    }
    $rows=@($packages.Values | Sort-Object { [version]$_.Version } -Descending)
    [pscustomobject]@{
        Products=@($products.Values | Sort-Object @{Expression={$_.SkuId -eq '0015'};Descending=$true},SkuId,WuCategoryId)
        CatalogVersions=[string[]]@($rows | ForEach-Object { $_.Version } | Select-Object -Unique)
        CatalogStatus=($status -join '. '); CatalogPackages=$rows
    }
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
    param([System.Xml.XmlDocument]$Document,[string]$Profile,[string]$Ring,[string]$Build,[string]$TargetArchitecture,$Product)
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
            $strong=''
            foreach ($additional in $file.SelectNodes("./*[local-name()='AdditionalDigest']")) {
                if ($additional.GetAttribute('Algorithm') -in @('SHA256','SHA-256') -and
                    (Get-CPDigestAlgorithm $additional.InnerText.Trim()) -eq 'SHA256') {
                    $strong=$additional.InnerText.Trim()
                    break
                }
            }
            $size=0L; [void][long]::TryParse([string]$file.GetAttribute('Size'),[ref]$size)
            $family=if ($isCP) {$script:PackageFamily} elseif ($publisherId) {"${packageName}_$publisherId"} else {''}
            [pscustomobject]@{
                ProductId=$script:ProductId; ProductName=$Product.ProductName; PackageFamilyName=$family
                PackageName=$packageName; PublisherId=$publisherId; IsCompanyPortal=$isCP
                WuCategoryId=$Product.WuCategoryId; Version=$ver; Architecture=$arch; Extension=$ext
                FileName=$name; UpdateID=$identity.UpdateID; Revision=$identity.Revision
                Digest=$digest; DigestAlgorithm=$algorithm; AdditionalSHA256=$strong; MaxDownloadSize=$size
                OSVersion=$Build; Profile=$Profile; ReleaseChannel=$Ring
            }
        }
    }
}

function Sort-CPCandidates {
    param([object[]]$Candidates)
    $Candidates | Sort-Object -Property @(
        @{Expression={ [version]$_.Version };Descending=$true},
        @{Expression={ $_.Extension -in @('.appxbundle','.msixbundle') };Descending=$true},
        @{Expression={ $_.ReleaseChannel -split ',' -contains 'Retail' };Descending=$true},
        @{Expression={ $_.DigestAlgorithm -eq 'SHA256' };Descending=$true},
        @{Expression={ $_.Provider -eq 'SFS' };Descending=$true},
        @{Expression={ $_.MaxDownloadSize };Descending=$true},
        @{Expression={ $_.FileName };Ascending=$true},
        @{Expression={ $_.UpdateID };Ascending=$true},
        @{Expression={ [int]$_.Revision };Descending=$true}
    )
}

function Get-CPProbe {
    param($Product,[string]$Profile,[string]$Ring,[string]$Build,[string]$TargetArchitecture,[string]$Mode)
    $attributes=Get-CPDeviceAttributes -Profile $Profile -Ring $Ring -Build $Build -Mode $Mode
    $lastChange=[datetime]::UtcNow.AddYears(-2).ToString('yyyy-MM-ddTHH:mm:ss.fffffffZ',[Globalization.CultureInfo]::InvariantCulture)
    $now=[datetime]::UtcNow
    $cookieBody=Expand-CPTemplate $script:CookieXML @{
        Created=$now.ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture); ExpiresCookie=$now.AddDays(27).ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture)
        LastChange=$lastChange; CurrentTime=$now.AddMilliseconds(7).ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture)
    }
    $script:CPRequestStage='GetCookie'
    $cookie=ConvertTo-CPXml (Invoke-CPRest -Uri $script:CookieURL -Method Post -Body $cookieBody)
    $token=$cookie.SelectSingleNode("//*[local-name()='GetCookieResult']")
    if (!$token) { throw 'GetCookie returned no result.' }
    $encrypted=$token.SelectSingleNode("./*[local-name()='EncryptedData']")
    $expiry=$token.SelectSingleNode("./*[local-name()='Expiration']")
    if (!$encrypted.InnerText -or !$expiry.InnerText) { throw 'GetCookie returned incomplete metadata.' }
    $now=[datetime]::UtcNow
    $queryXml=if ($Mode -eq 'Acquisition') { $script:AcquireXML } else { $script:WUIDReqXML }
    $syncBody=Expand-CPTemplate $queryXml @{
        Caller='E:Interactive=1&IsSeeker=1&Acquisition=1&SheddingAware=1&Id=Acquisition%3BMicrosoft.WindowsStore_8wekyb3d8bbwe'
        CookieValue=$encrypted.InnerText; CookieExpiration=$expiry.InnerText; WuCategoryId=$Product.WuCategoryId; ReleaseType=$Ring
        Locale=$script:Locale; OSSkuId=$script:Sku; OSVersion=$Build; DeviceAttributes=$attributes
        Created=$now.ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture); ExpiresSync=$now.AddMinutes(5).ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture)
    }
    $script:CPRequestStage='SyncUpdates'
    $response=ConvertTo-CPXml (Invoke-CPRest -Uri $script:CookieURL -Method Post -Body $syncBody)
    # Inspect names before the extension, architecture and publisher checks.
    # Return only versions. Never export the SOAP body or temporary links.
    $raw=@([regex]::Matches($response.OuterXml,'(?i)Microsoft\.CompanyPortal_(\d+\.\d+\.\d+\.\d+)_(x86|x64|arm64|neutral)_') |
        Where-Object { $_.Groups[2].Value -in @('neutral',$TargetArchitecture) } |
        ForEach-Object {$_.Groups[1].Value} | Sort-Object -Unique)
    $cut=$response.SelectSingleNode("//*[local-name()='SyncUpdatesResult']/*[local-name()='Truncated']")
    $incomplete=($null -ne $cut -and $cut.InnerText.Trim() -in @('true','1'))
    $issue=''
    try {
        $items=@(ConvertFrom-CPMetadata -Document $response -Profile $Profile -Ring $Ring -Build $Build -TargetArchitecture $TargetArchitecture -Product $Product)
    } catch { $issue=Get-CPProblem $_; $items=@() }
    [pscustomobject]@{RawVersions=$raw;Truncated=$incomplete;Items=$items;Issue=$issue}
}

function Format-CPVersions($Values) {
    $valuesFound=@($Values | Where-Object {$_} | Sort-Object -Property { [version]$_ } -Descending -Unique)
    if ($valuesFound.Count) { return ($valuesFound -join ', ') }
    return 'none'
}

function Get-CPVersions($Values) {
    $Values | Where-Object {$_} | Sort-Object -Property { [version]$_ } -Descending -Unique
}

function Get-CPProblem($Failure) {
    if ($Failure.Exception.Response) { return "HTTP $([int]$Failure.Exception.Response.StatusCode)" }
    $msg=$Failure.Exception.Message -replace 'https?://\S+','[URL]'
    if ($msg.Length -gt 220) { $msg=$msg.Substring(0,220) }
    $msg
}

function Invoke-CPScan {
    param([string]$StoreMarket,[string]$Arch,[string]$Build)
    $catalog=Get-CPRetailCatalog -Market $StoreMarket -TargetArchitecture $Arch -Build $Build
    $details=New-Object 'System.Collections.Generic.List[object]'
    $offers=@(); $deps=@(); $raw=@()
    $complete=($catalog.CatalogStatus -eq 'DisplayCatalog OK. StoreEdge OK' -and $catalog.Products.Count -gt 0)
    $queries=@(
        [pscustomobject]@{Mode='Acquisition';Build=$Build}
        [pscustomobject]@{Mode='Update';Build=$Build}
    )
    # A generic Windows 11 Retail acquisition can differ from a preview OS build.
    # Never ask for a target later than the actual requested Windows version.
    if (!$CurrentOSOnly -and [version]$Build -gt [version]'10.0.22631.0') {
        $queries+=[pscustomobject]@{Mode='Acquisition';Build='10.0.22631.0'}
    }
    $skipFe3=$false
    foreach ($product in $catalog.Products) {
        $status='OK'; $sfs=@()
        try {
            $sfs=@(Get-CPSfsCandidates -Product $product -TargetArchitecture $Arch -Build $Build)
            $offers+=$sfs
        } catch { $status=Get-CPProblem $_; $complete=$false }
        $details.Add([pscustomobject]@{
            Source='SFS'; Query='Latest'; OSVersion=$Build; Versions=(Format-CPVersions $sfs.Version)
            Status=$status; RawVersions=''; Category=$product.WuCategoryId
        })
        foreach ($query in $queries) {
            $mode=$query.Mode; $targetOS=$query.Build
            $status='OK'; $cp=@(); $names=@()
            if ($skipFe3) { $status='Skipped after service failure' }
            else {
                try {
                    Write-Verbose "Windows Update $mode for $targetOS ($Arch)"
                    $probe=Get-CPProbe -Product $product -Profile $Arch -Ring Retail -Build $targetOS -TargetArchitecture $Arch -Mode $mode
                    $names=@($probe.RawVersions)
                    $raw+=$names
                    if ($probe.Issue) { $status=$probe.Issue }
                    if ($probe.Truncated) { $status='Truncated response' }
                    foreach ($row in $probe.Items) {
                        $origin=[pscustomobject]@{Profile=$Arch;Channel='Retail';Mode=$mode;Build=$targetOS}
                        $row | Add-Member -NotePropertyMembers @{Provider='FE3';Origins=@($origin);Query=$mode}
                        if ($row.IsCompanyPortal) { $cp+=$row } else { $deps+=$row }
                    }
                    $offers+=$cp
                } catch {
                    $status=Get-CPProblem $_
                    if ($status -in @('HTTP 407','HTTP 429') -or ($script:CPRequestStage -eq 'GetCookie' -and $status -in @('HTTP 401','HTTP 403','HTTP 503'))) { $skipFe3=$true }
                }
            }
            if ($status -ne 'OK') { $complete=$false }
            $details.Add([pscustomobject]@{
                Source='FE3'; Query=$mode; OSVersion=$targetOS; Versions=(Format-CPVersions $cp.Version)
                Status=$status; RawVersions=(Format-CPVersions $names); Category=$product.WuCategoryId
            })
        }
    }
    $all=@(Get-CPVersions $offers.Version)
    $highest=$null; $selected=@()
    if ($all.Count) {
        $highest=$all[0]
        # Retain every offered version for the UI and exact requests. The action
        # filters the retry pool to one version before starting a transfer.
        $seen=@{}
        foreach ($o in @(Sort-CPCandidates -Candidates $offers)) {
            $key="$($o.Provider)|$($o.UpdateID)|$($o.Revision)|$($o.Digest)|$($o.FileName)"
            if ($seen.ContainsKey($key)) { $seen[$key].Origins+=$o.Origins; continue }
            $catalogHashes=@($catalog.CatalogPackages | Where-Object {
                $_.Version -eq $o.Version -and $_.Architecture -eq $o.Architecture -and
                $_.Extension -eq $o.Extension -and $_.DigestAlgorithm -eq 'SHA256'
            } | ForEach-Object {$_.Digest})
            $o | Add-Member -NotePropertyName CatalogSHA256 -NotePropertyValue $catalogHashes
            $seen[$key]=$o; $selected+=$o
        }
    }
    $seenVersions=@(Get-CPVersions (@($catalog.CatalogVersions)+$all))
    $newer=$false
    if ($catalog.CatalogVersions.Count -and (!$highest -or [version]$catalog.CatalogVersions[0] -gt [version]$highest)) { $newer=$true }
    $unmatched=@(Get-CPVersions $raw | Where-Object { !$highest -or [version]$_ -gt [version]$highest })
    if ($unmatched.Count) { $complete=$false }
    $summary=[pscustomobject]@{
        Market=$StoreMarket; Channel='Retail'; Architecture=$Arch; OSVersion=$Build
        HighestObservedVersion=($seenVersions | Select-Object -First 1); HighestOfferedVersion=$highest; CatalogVersions=$catalog.CatalogVersions
        Fe3Versions=@(Get-CPVersions ($offers | Where-Object {$_.Provider -eq 'FE3'} | ForEach-Object {$_.Version}))
        SfsVersions=@(Get-CPVersions ($offers | Where-Object {$_.Provider -eq 'SFS'} | ForEach-Object {$_.Version}))
        ObservedVersions=$seenVersions; HigherUnresolvedNames=$unmatched
        CatalogAhead=$newer; CatalogStatus=$catalog.CatalogStatus; IsComplete=$complete
        Offers=@(foreach ($offer in $selected) { Get-CPOfferView -Candidate $offer -Latest ($seenVersions | Select-Object -First 1) })
        Diagnostics=$details.ToArray(); ScannedAtUtc=[datetime]::UtcNow.ToString('o')
    }
    [pscustomobject]@{Summary=$summary;Candidates=$selected;Dependencies=$deps;Catalog=$catalog}
}

function Test-CPMicrosoftUrl([string]$Url) {
    if (!$Url -or $Url -match '[\x00-\x20"\\\x7f]' -or $Url -notmatch '^https?://[a-z0-9.-]+(?::(?:80|443))?/') { return $false }
    $u=$null
    if (![uri]::TryCreate($Url,[UriKind]::Absolute,[ref]$u) -or $u.UserInfo -or $u.Fragment -or !$u.IsDefaultPort) { return $false }
    $h=$u.DnsSafeHost.ToLowerInvariant()
    if ($u.Scheme -eq 'http' -and $HttpsOnly) { return $false }
    return ($h -eq 'delivery.mp.microsoft.com' -or $h.EndsWith('.delivery.mp.microsoft.com') -or
        $h -eq 'download.windowsupdate.com' -or $h.EndsWith('.download.windowsupdate.com'))
}

function Get-CPDeliveryUrls {
    param([string]$Address,$Candidate,[switch]$IssuedOnly)
    # This function only receives URLs from HTTPS Microsoft metadata. Do not
    # recreate the query string of a signed delivery URL or invent an HTTP URL.
    if (!$Address) { return }
    if ($Address -match '^https://') {
        if (Test-CPMicrosoftUrl $Address) { $Address }
        return
    }
    if ($Address -notmatch '^http://[a-z0-9.-]+(?::80)?/') { return }
    $secure=$Address -replace '^http://([a-z0-9.-]+)(?::80)?/', 'https://$1/'
    if (!(Test-CPMicrosoftUrl $secure)) { return }
    if (!$IssuedOnly) { $secure }
    if ($HttpsOnly -or !(Test-CPMicrosoftUrl $Address)) { return }
    $strong=($Candidate.DigestAlgorithm -eq 'SHA256' -and (Get-CPDigestAlgorithm $Candidate.Digest) -eq 'SHA256')
    if (!$strong -and (Get-CPDigestAlgorithm $Candidate.AdditionalSHA256) -eq 'SHA256') { $strong=$true }
    if (!$strong) {
        foreach ($hash in $Candidate.CatalogSHA256) {
            if ((Get-CPDigestAlgorithm $hash) -eq 'SHA256') { $strong=$true; break }
        }
    }
    if ($strong) { $Address }
    else { Write-Verbose 'Only HTTPS is eligible for this file. Microsoft metadata did not supply a SHA256.' }
}

function Get-CPTransferProblem {
    param($Failure)
    $exception=$Failure.Exception
    if (!$exception) { $exception=$Failure }
    $messages=@()
    while ($exception -and $messages.Count -lt 7) {
        if ($exception -isnot [System.Management.Automation.MethodInvocationException] -and
            $exception -isnot [System.AggregateException]) {
            $text=([string]$exception.Message) -replace '(?i)https?://\S+','[delivery URL]'
            $text=$text -replace '(?i)(?:\?|&|\b)(?:P\d+|sig|token|key)=[^\s]*','[query]'
            $text=($text -replace '[\r\n\t]+',' ').Trim()
            if ($text.Length -gt 680) { $text=$text.Substring(0,680) }
            if ($text -and $text -notin $messages) { $messages+=$text }
        }
        if ($exception -is [System.AggregateException]) { $exception=$exception.Flatten().InnerExceptions[0] }
        else { $exception=$exception.InnerException }
    }
    if (!$messages.Count) { return 'Transfer failed without an inner error.' }
    $messages -join ' | '
}

function Get-CPFileLocations {
    param($Candidate,[int]$Attempt=1,[switch]$IssuedOnly)
    if ($Candidate.Provider -eq 'SFS') { Get-CPSfsFileLocations -Candidate $Candidate -IssuedOnly:$IssuedOnly; return }
    # Resolve temporary delivery URLs only at download time.
    $seen=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal); $errors=New-Object 'System.Collections.Generic.List[string]'
    # Replay the profile and Windows build which returned the package.
    $origins=@($Candidate.Origins | Group-Object -Property Profile,Channel,Mode,Build | ForEach-Object {$_.Group[0]} | Sort-Object -Property @{Expression={$_.Channel -eq 'Retail'};Descending=$true},Channel,Profile)
    # Start subsequent attempts with a different matching Store offer.
    for ($i=0; $i -lt $origins.Count; $i++) {
        $origin=$origins[($i+$Attempt-1) % $origins.Count]
        Write-Verbose "Resolving $($Candidate.PackageName) $($Candidate.Version) using FE3 $($origin.Mode) for $($origin.Build)"
        try {
            $now=[datetime]::UtcNow
            $template=$script:FE3ReqXML
            if ($origin.Mode -eq 'Acquisition') { $template=$template.Replace('{ReleaseType}','<User />') }
            $body=Expand-CPTemplate $template @{
                UpdateID=$Candidate.UpdateID; RevisionNumber=$Candidate.Revision; ReleaseType=$origin.Channel
                Locale=$script:Locale; OSSkuId=$script:Sku; OSVersion=$Candidate.OSVersion
                Created=$now.ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture); ExpiresSync=$now.AddMinutes(5).ToString('yyyy-MM-ddTHH:mm:ss.fffZ',[Globalization.CultureInfo]::InvariantCulture)
                DeviceAttributes=(Get-CPDeviceAttributes -Profile $origin.Profile -Ring $origin.Channel -Build $origin.Build -Mode $origin.Mode)
            }
            $doc=ConvertTo-CPXml (Invoke-CPRest -Uri ($script:CookieURL+'/secured') -Method Post -Body $body)
            foreach ($location in @($doc.SelectNodes("//*[local-name()='FileLocation']"))) {
                $dn=$location.SelectSingleNode("./*[local-name()='FileDigest']")
                $un=$location.SelectSingleNode("./*[local-name()='Url']")
                if (-not $dn -or -not $un) { continue }
                if ($dn.InnerText.Trim() -cne $Candidate.Digest) { continue }
                foreach ($address in @(Get-CPDeliveryUrls -Address $un.InnerText.Trim() -Candidate $Candidate -IssuedOnly:$IssuedOnly)) {
                    [void]$seen.Add($address)
                }
            }
            if ($seen.Count) { break }
        } catch {
            $errors.Add("$($origin.Profile)/$($origin.Channel) $(Get-CPTransferProblem $_)")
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
    $platforms=@(foreach ($node in $Xml.DocumentElement.SelectNodes("./*[local-name()='Dependencies']/*[local-name()='TargetDeviceFamily']")) {
        [pscustomobject]@{Name=$node.GetAttribute('Name');Minimum=$node.GetAttribute('MinVersion')}
    })
    [pscustomobject]@{Platforms=$platforms;Name=$name;Publisher=$publisher;PublisherId=(Get-CPPublisherId $publisher);Version=$ver;Architecture=$arch;IsFramework=[bool]($frameworkNode -and $frameworkNode.InnerText -in @('true','1'));IsResource=[bool]($resourceNode -and $resourceNode.InnerText -in @('true','1'));Dependencies=$dependencies}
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
    if ($Candidate.CatalogSHA256 -or $Candidate.AdditionalSHA256) {
        $strong=if ($Candidate.DigestAlgorithm -eq 'SHA256') { $actual } else { Get-CPFileDigest -Path $Path -Algorithm SHA256 }
        if ($Candidate.CatalogSHA256 -and $strong -cnotin $Candidate.CatalogSHA256) { throw 'Package differs from the Microsoft Store catalog SHA256.' }
        if ($Candidate.AdditionalSHA256 -and $strong -cne $Candidate.AdditionalSHA256) { throw 'Package differs from the Windows Update SHA256.' }
    }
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
    if ($TargetArchitecture -ne 'All' -and ($FrameworkOnly -or $expectedName -eq $script:PackageName)) {
        $payloads=@(Read-CPPackagePayloads -Path $Path -TargetArchitecture $TargetArchitecture)
        foreach ($payload in $payloads) {
            if ($payload.Platforms.Count -and !@($payload.Platforms | Where-Object {
                $_.Name -in @('Windows.Desktop','Windows.Universal') -and [version]$_.Minimum -le $script:TargetWindowsVersion
            }).Count) { throw "The $TargetArchitecture payload is not compatible with Windows $script:TargetWindowsVersion." }
            if ($FrameworkOnly -and (-not $payload.IsFramework -or ($MinimumVersion -and [version]$payload.Version -lt [version]$MinimumVersion))) { throw "Framework $expectedName does not meet the manifest's minimum version/type requirement." }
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
        Provider=$(if ($Candidate.Provider) {$Candidate.Provider} else {'FE3'})
        Status=$Status; Name=$Candidate.PackageName; Version=$Candidate.Version; FilePath=$Path; DownloadFolder=$Folder
        Architecture=$Candidate.Architecture; Channels=$Candidate.ReleaseChannel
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
    # WaitAny times out without wrapping a fault in AggregateException.
    if ([Threading.Tasks.Task]::WaitAny([Threading.Tasks.Task[]]@($Task),[int]$wait) -lt 0) { throw 'Download stalled or exceeded its time limit.' }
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
    $phase='opening client'; [long]$bytes=0
    $handler=$null; $client=$null; $cancel=$null; $response=$null; $source=$null; $destination=$null
    try {
        $handler=[System.Net.Http.HttpClientHandler]::new()
        $handler.AllowAutoRedirect=$false
        $client=[System.Net.Http.HttpClient]::new($handler)
        $client.Timeout=[TimeSpan]::FromSeconds([Math]::Min(60,$TimeoutSeconds))
        $cancel=[System.Threading.CancellationTokenSource]::new()
        $cancel.CancelAfter([TimeSpan]::FromSeconds($TimeoutSeconds))
        for ($hop=0; $hop -le 5; $hop++) {
            $phase='requesting headers'
            $task=$client.GetAsync($Url,[System.Net.Http.HttpCompletionOption]::ResponseHeadersRead,$cancel.Token)
            $response=Wait-CPTransferTask -Task $task -Clock $clock -TimeoutSeconds $TimeoutSeconds
            $code=[int]$response.StatusCode
            if ($code -in @(301,302,303,307,308)) {
                if ($hop -eq 5) { throw 'Too many Microsoft CDN redirects.' }
                $Url=Get-CPRedirectUrl -CurrentUrl $Url -Location ([string]$response.Headers.Location)
                $response.Dispose(); $response=$null
                continue
            }
            $phase="checking HTTP $code"
            if ($code -ne 200) { throw "Unexpected HTTP status $code for a complete package download." }
            break
        }
        $total=[long]$response.Content.Headers.ContentLength
        $phase='opening response stream'
        $source=Wait-CPTransferTask -Task ($response.Content.ReadAsStreamAsync()) -Clock $clock -TimeoutSeconds $TimeoutSeconds
        $phase='creating temporary file'
        $destination=[IO.FileStream]::new($Path,[IO.FileMode]::CreateNew,[IO.FileAccess]::Write,[IO.FileShare]::None,1048576,[IO.FileOptions]::SequentialScan)
        $buffer=New-Object byte[] 1048576
        [long]$bytes=0; $lastProgress=-1000.0
        while ($true) {
            $phase='reading package'
            $task=$source.ReadAsync($buffer,0,$buffer.Length,$cancel.Token)
            $count=Wait-CPTransferTask -Task $task -Clock $clock -TimeoutSeconds $TimeoutSeconds
            if ($count -eq 0) { break }
            $phase='writing package'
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
    } catch {
        $reason=Get-CPTransferProblem $_
        throw "$phase after $bytes bytes. $reason"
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
    if (!$env:SystemRoot -or $env:OS -ne 'Windows_NT') { return }
    foreach ($relative in @('Sysnative\curl.exe','System32\curl.exe')) {
        $candidate=Join-Path $env:SystemRoot $relative
        if ([IO.File]::Exists($candidate)) { return $candidate }
    }
}

function Invoke-CPCurlTransfer {
    param([string]$Url,[string]$Path,[string]$Label,[int]$TimeoutSeconds)
    $exe=Get-CPCurlPath
    if (!$exe) { throw 'Windows curl.exe is unavailable. Use -DownloadMethod Auto or HttpClient.' }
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
            $psi.Arguments='--disable --globoff --silent --show-error --fail --connect-timeout 20 --speed-time 60 --speed-limit 1 --max-time '+$seconds+' --proto =http,https --output "'+$Path+'" --write-out "%{http_code}\n%{redirect_url}" --config -'
            $psi.RedirectStandardInput=$true
            $psi.UseShellExecute=$false; $psi.CreateNoWindow=$true
            $psi.RedirectStandardOutput=$true; $psi.RedirectStandardError=$true
            $process=[Diagnostics.Process]::new(); $process.StartInfo=$psi
            $started=$false
            try {
                $started=$process.Start()
                if (-not $started) { throw 'Could not start curl.exe.' }
                $stdout=$process.StandardOutput.ReadToEndAsync()
                $stderr=$process.StandardError.ReadToEndAsync()
                # Supply the temporary URL through stdin, never through the process command line.
                $process.StandardInput.WriteLine('url = "'+$Url+'"')
                $process.StandardInput.Close()
                while (-not $process.WaitForExit(1000)) {
                    [void](Get-CPTransferRemaining -Clock $clock -TimeoutSeconds $TimeoutSeconds)
                    $bytes=if ([IO.File]::Exists($Path)) { ([IO.FileInfo]::new($Path)).Length } else { 0 }
                    Write-CPTransferProgress -Label $Label -Method 'Curl' -Bytes $bytes -Total 0 -Clock $clock
                }
                $outText=$stdout.GetAwaiter().GetResult()
                $errText=$stderr.GetAwaiter().GetResult()
                if ($process.ExitCode -ne 0) {
                    $status=($outText -split '\r?\n',2)[0]
                    if ($status -notmatch '^[1-5][0-9][0-9]$') { $status='no response' }
                    throw "curl.exe exit $($process.ExitCode), HTTP $status. $($errText.Trim())"
                }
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
    if (!(Test-CPMicrosoftUrl $Url)) { throw 'Unexpected Microsoft delivery URL.' }
    $endpoint=([uri]$Url).DnsSafeHost + " (" + ([uri]$Url).Scheme + ")"
    $methods=@($DownloadMethod)
    if ($DownloadMethod -eq 'Auto') {
        $methods=@('HttpClient')
        if (Get-CPCurlPath) { $methods=@('Curl','HttpClient') }
    }
    $failures=@()
    $timer=[Diagnostics.Stopwatch]::StartNew()
    foreach ($method in $methods) {
        if ([IO.File]::Exists($Path)) { throw 'Transfer target is already in use.' }
        $seconds=[int][Math]::Ceiling((Get-CPTransferRemaining -Clock $timer -TimeoutSeconds $DownloadTimeoutSec)/1000.0)
        Write-Verbose "$Label via $method on $endpoint"
        try {
            if ($method -eq 'Curl') {
                Invoke-CPCurlTransfer -Url $Url -Path $Path -Label $Label -TimeoutSeconds $seconds
            } else {
                Invoke-CPHttpTransfer -Url $Url -Path $Path -Label $Label -TimeoutSeconds $seconds
            }
            return $method
        } catch {
            $reason=Get-CPTransferProblem $_
            $line="$method on $endpoint failed. $reason"
            $failures+=$line
            Write-Verbose $line
            if ([IO.File]::Exists($Path)) { [IO.File]::Delete($Path) }
        }
    }
    throw ($failures -join ' / ')
}

function Save-CPPackage {
    param([string]$Folder,[object[]]$Candidates,[string]$TargetArchitecture,[bool]$Redownload=$false,[string]$RequiredPublisherId,[string]$MinimumVersion,[switch]$FrameworkOnly)
    if ($Candidates.Count -eq 0) { throw 'No candidate was supplied.' }
    $packageName=$Candidates[0].PackageName
    if (-not $Redownload) {
        $existing=Find-CPExisting -Folder $Folder -Candidates $Candidates -TargetArchitecture $TargetArchitecture -RequiredPublisherId $RequiredPublisherId -MinimumVersion $MinimumVersion -FrameworkOnly:$FrameworkOnly
        if ($existing) { return (New-CPResult -Status 'Current' -Candidate $existing.Candidate -Path $existing.Path -Folder $Folder) }
    }
    [void][IO.Directory]::CreateDirectory($Folder)
    $errors=New-Object 'System.Collections.Generic.List[string]'
    try {
        foreach ($candidate in $Candidates) {
            for ($attempt=1; $attempt -le 3; $attempt++) {
                Write-Progress -Id 1 -Activity "Downloading $packageName $($candidate.Version)" -Status "Resolving Microsoft CDN URL (attempt $attempt of 3)" -PercentComplete -1
                try { $urls=@(Get-CPFileLocations -Candidate $candidate -Attempt $attempt) }
                catch {
                    $problem="CDN lookup $($candidate.UpdateID) attempt $attempt. $(Get-CPTransferProblem $_)"
                    $errors.Add($problem)
                    Write-Verbose $problem
                    if ($attempt -lt 3) { Start-Sleep -Seconds (2*$attempt) }
                    continue
                }
                foreach ($url in $urls) {
                    $tmp=Join-Path $Folder ('.CP_'+[guid]::NewGuid().ToString('N')+'.part')
                    try {
                        Write-Progress -Id 1 -Activity "Downloading $packageName $($candidate.Version)" -Status "Downloading and validating $($candidate.Architecture) package (attempt $attempt of 3)" -PercentComplete -1
                        $usedMethod=Invoke-CPFileTransfer -Url $url -Path $tmp -Label "Downloading $packageName $($candidate.Version)"
                        $identity=Assert-CPPackage -Path $tmp -Candidate $candidate -TargetArchitecture $TargetArchitecture -RequiredPublisherId $RequiredPublisherId -MinimumVersion $MinimumVersion -FrameworkOnly:$FrameworkOnly
                        $name=Get-CPPackageFileName $candidate
                        $destination=Join-Path $Folder $name
                        Move-Item -LiteralPath $tmp -Destination $destination -Force -ErrorAction Stop
                        $saved=New-CPResult -Status 'Downloaded' -Candidate $candidate -Path $destination -Folder $Folder
                        $saved | Add-Member -NotePropertyName DownloadMethod -NotePropertyValue $usedMethod
                        $saved | Add-Member -NotePropertyName DeliveryHost -NotePropertyValue ([uri]$url).DnsSafeHost
                        return $saved
                    } catch {
                        $problem=Get-CPTransferProblem $_
                        $errors.Add($problem)
                        Write-Verbose "$packageName $($candidate.Version) attempt $attempt failed. $problem"
                    } finally { if (Test-Path -LiteralPath $tmp) { Remove-Item -LiteralPath $tmp -Force -ErrorAction SilentlyContinue } }
                }
                if ($attempt -lt 3) { Start-Sleep -Seconds (2*$attempt) }
            }
        }
        $last=if ($errors.Count) { (@($errors | Select-Object -Unique | Select-Object -Last 3) -join ' / ') } else { 'No valid payload returned.' }
        throw "Could not download and verify $packageName $($Candidates[0].Version). $last"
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
            if ($OnlyCheck) {
                $present=Find-CPExisting -Folder $depFolder -Candidates $candidates -TargetArchitecture $arch -RequiredPublisherId $req.PublisherId -MinimumVersion $req.MinVersion -FrameworkOnly
                if (!$present) {
                    $resolved[$key]=[pscustomobject]@{Name=$req.Name;PublisherId=$req.PublisherId;Architecture=$arch;MinVersion=$req.MinVersion;PayloadVersion='';Version='';FilePath='';Status='Missing';Verified=$false;SHA256=''}
                    continue
                }
                $dep=New-CPResult -Status 'Current' -Candidate $present.Candidate -Path $present.Path -Folder $depFolder
            } elseif (-not $candidates.Count) {
                throw "Required dependency $($req.Name) >= $($req.MinVersion) ($arch, publisher $($req.PublisherId)) was not found in the selected Microsoft Store metadata. The Company Portal file remains in $Folder."
            } else {
                $dep=Save-CPPackage -Folder $depFolder -Candidates $candidates -TargetArchitecture $arch -Redownload $Redownload -RequiredPublisherId $req.PublisherId -MinimumVersion $req.MinVersion -FrameworkOnly
            }
            $payloadVersion=''
            if ($dep.Verified) {
                $payloads=@(Read-CPPackagePayloads -Path $dep.FilePath -TargetArchitecture $arch)
                $payloadVersion=($payloads | Sort-Object -Property @{Expression={[version]$_.Version}} | Select-Object -First 1).Version
                foreach ($payload in $payloads) {
                    foreach ($child in $payload.Dependencies) { $queue.Enqueue([pscustomobject]@{Requirement=$child;Architecture=$arch}) }
                }
            }
            $resolved[$key]=[pscustomobject]@{Name=$req.Name;Publisher=$req.Publisher;PublisherId=$req.PublisherId;Architecture=$arch;MinVersion=$req.MinVersion;PayloadVersion=$payloadVersion;Version=$dep.Version;FilePath=$dep.FilePath;Status=$dep.Status;Verified=$dep.Verified;FileDigest=$dep.FileDigest;DigestAlgorithm=$dep.DigestAlgorithm;SHA256=(Get-FileHash -LiteralPath $dep.FilePath -Algorithm SHA256).Hash}
        }
    } finally { Write-Progress -Id 2 -Activity 'Resolving manifest dependencies' -Completed }
    @($resolved.Values | Sort-Object Name,Architecture)
}

function Get-CPNativeArchitecture {
    $value=$env:PROCESSOR_ARCHITEW6432
    if (-not $value) { $value=$env:PROCESSOR_ARCHITECTURE }
    switch ($value) { 'AMD64' { 'x64' }; 'x86' { 'x86' }; 'ARM64' { 'arm64' }; default { throw "Cannot determine native Windows architecture: $value" } }
}

# Store file lookup. Mirrors the request shapes used by WinGet.
# https://github.com/microsoft/winget-cli/blob/master/src/AppInstallerCommonCore/MSStoreDownload.cpp
# https://github.com/microsoft/sfs-client/tree/main/client/src/details
# The SFS content version identifies a list of files. Only FileMoniker gives the app version.
function Invoke-CPSfsRequest {
    param([string]$ContentName,[string]$ContentVersion)
    $id=[guid]::Empty
    if (![guid]::TryParseExact($ContentName,'D',[ref]$id) -or $id -eq [guid]::Empty) { throw 'Invalid Store category ID for SFS.' }
    $base="https://storeapps.api.cdp.microsoft.com/api/v2/contents/storeapps/namespaces/default/names/$id/versions"
    $request=@{Method='Post';ContentType='application/json';UseBasicParsing=$true;TimeoutSec=25;MaximumRedirection=0;ErrorAction='Stop'}
    if ($PSBoundParameters.ContainsKey('ContentVersion')) {
        if ($ContentVersion -notmatch '\A[0-9]{1,10}(?:\.[0-9]{1,10}){3}\z') { throw 'Invalid SFS content version.' }
        $request.Uri="$base/$ContentVersion/files?action=GenerateDownloadInfo"
        $request.Body=''
    } else {
        $request.Uri="$base/latest?action=select"
        $request.Body='{"TargetingAttributes":{}}'
    }
    $result=Invoke-RestMethod @request
    if ($null -eq $result -or $result -is [string]) { throw 'Unexpected Store SFS response.' }
    $result
}

function Get-CPSfsHttpsUrl([string]$Address) {
    $uri=$null
    if (![uri]::TryCreate($Address,[UriKind]::Absolute,[ref]$uri) -or !$uri.IsDefaultPort -or
        $uri.UserInfo -or $uri.Fragment -or $uri.Scheme -notin @('http','https')) { return }
    $url=$uri.AbsoluteUri -replace '^http://','https://'
    if (Test-CPMicrosoftUrl $url) { $url }
}

function Get-CPSfsCandidates {
    param($Product,[ValidateSet('x64','x86','arm64','All')][string]$TargetArchitecture,[string]$Build)
    $name=[string]$Product.WuCategoryId
    if ($Product.ProductId -ne $script:ProductId -or $Product.PackageFamilyName -ne $script:PackageFamily) { throw 'Unexpected Store product for SFS.' }
    $os=[version]$Build
    $info=Invoke-CPSfsRequest -ContentName $name
    $content=$info.ContentId
    if ($content.Namespace -ne 'default' -or $content.Name -ne $name -or
        [string]$info.UpdateId -notmatch '\A[a-z0-9_.:{}-]{1,128}\z') { throw 'Unexpected Store SFS content identity.' }
    $files=Invoke-CPSfsRequest -ContentName $name -ContentVersion $content.Version
    $seen=@{}
    foreach ($file in $files) {
        $moniker=[string]$file.FileMoniker
        $match=[regex]::Match($moniker,'(?i)\AMicrosoft\.CompanyPortal_([0-9]{1,5}(?:\.[0-9]{1,5}){3})_(neutral|x64|x86|arm64)_(~?)_8wekyb3d8bbwe\z')
        if (!$match.Success) { continue }
        $version=$match.Groups[1].Value
        $arch=$match.Groups[2].Value.ToLowerInvariant()
        if ($TargetArchitecture -ne 'All' -and $arch -notin @('neutral',$TargetArchitecture)) { continue }
        if ([string]$file.FileId -notmatch '(?i)(\.(?:appx|msix)(?:bundle)?)\z') { continue }
        $ext=$Matches[1].ToLowerInvariant()
        if ($ext.EndsWith('bundle') -ne ($match.Groups[3].Value -eq '~')) { continue }
        $applicable=$false
        foreach ($target in $file.ApplicabilityDetails.PlatformApplicabilityForPackage) {
            if ($target -match '\A(?:desktop|universal)(?:=([0-9]{1,5}(?:\.[0-9]{1,5}){3}))?,?\z' -and
                (!$Matches[1] -or $os -ge [version]$Matches[1])) { $applicable=$true; break }
        }
        if (!$applicable) { continue }
        $supported=@($file.ApplicabilityDetails.Architectures | ForEach-Object { $_ -replace '^amd64$','x64' })
        $profiles=@('x64','x86','arm64' | Where-Object {
            ($TargetArchitecture -eq 'All' -or $_ -eq $TargetArchitecture) -and ($arch -eq 'neutral' -or $_ -eq $arch) -and
            ($_ -in $supported -or 'none' -in $supported -or 'neutral' -in $supported)
        })
        if (!$profiles.Count) { continue }
        $digest=[string]$file.Hashes.Sha256
        $size=0L
        if ((Get-CPDigestAlgorithm $digest) -ne 'SHA256' -or ![long]::TryParse([string]$file.SizeInBytes,[ref]$size) -or
            $size -le 0 -or !(Get-CPSfsHttpsUrl $file.Url)) { continue }
        $key="$moniker$ext|$digest"
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key]=$true
        [pscustomobject]@{
            ProductId=$script:ProductId; ProductName=$Product.ProductName; PackageFamilyName=$script:PackageFamily
            PackageName=$script:PackageName; PublisherId='8wekyb3d8bbwe'; IsCompanyPortal=$true
            WuCategoryId=$name; Version=$version; Architecture=$arch; Extension=$ext; FileName="$moniker$ext"
            UpdateID=[string]$info.UpdateId; Revision=0; Digest=$digest; DigestAlgorithm='SHA256'; MaxDownloadSize=$size
            OSVersion=$Build; Origins=@($profiles | ForEach-Object { [pscustomobject]@{Profile=$_;Channel='Retail'} })
            ReleaseChannel='Retail'; Profiles=($profiles -join ',')
            Provider='SFS'; SfsContentName=$name; SfsContentVersion=[string]$content.Version; SfsFileMoniker=$moniker
        }
    }
}

function Get-CPSfsFileLocations {
    param($Candidate,[switch]$IssuedOnly)
    if ($Candidate.Provider -ne 'SFS' -or $Candidate.SfsContentName -ne $Candidate.WuCategoryId -or
        $Candidate.PackageFamilyName -ne $script:PackageFamily -or $Candidate.PackageName -ne $script:PackageName -or
        $Candidate.DigestAlgorithm -ne 'SHA256' -or (Get-CPDigestAlgorithm $Candidate.Digest) -ne 'SHA256' -or
        $Candidate.Extension -notin $script:Extensions) { throw 'Invalid SFS package information.' }
    $files=Invoke-CPSfsRequest -ContentName $Candidate.SfsContentName -ContentVersion $Candidate.SfsContentVersion
    $seen=New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    foreach ($file in $files) {
        if ($file.FileMoniker -cne $Candidate.SfsFileMoniker -or $file.Hashes.Sha256 -cne $Candidate.Digest -or
            $file.SizeInBytes -ne $Candidate.MaxDownloadSize -or !([string]$file.FileId).EndsWith($Candidate.Extension,[StringComparison]::OrdinalIgnoreCase)) { continue }
        foreach ($url in @(Get-CPDeliveryUrls -Address $file.Url -Candidate $Candidate -IssuedOnly:$IssuedOnly)) { [void]$seen.Add($url) }
    }
    if (!$seen.Count) { throw "SFS no longer returned a matching Microsoft URL for $($Candidate.FileName). Scan again." }
    $seen | Sort-Object -Property @{Expression={ $_ -match '^https://' };Descending=$true}
}

function Invoke-CPWinGet {
    param([string[]]$Arguments)
    if ($env:OS -ne 'Windows_NT') { throw 'WinGet fallback requires Windows.' }
    $aliasPath=Join-Path $env:LOCALAPPDATA 'Microsoft\WindowsApps\winget.exe'
    if (![IO.File]::Exists($aliasPath)) { throw 'The Windows App Installer winget.exe alias is unavailable.' }
    $log=& $aliasPath @Arguments 2>&1
    if ($LASTEXITCODE -ne 0) { throw "WinGet download failed with exit code $LASTEXITCODE. Check the msstore source and its agreements." }
}

function Save-CPStoreFallback {
    param([string]$Folder,[object[]]$Packages,[string]$TargetArchitecture,[string]$Wanted)
    # Use only the registered Windows App Installer alias.
    # WinGet is a fallback transport for the exact highest Store package.
    # No agreements are accepted on behalf of the user.
    $matching=@($Packages | Where-Object { $_.Version -eq $Wanted -and $_.DigestAlgorithm -eq 'SHA256' })
    if (!$matching.Count) { throw "No Store SHA256 for WinGet verification of $Wanted." }
    [void][IO.Directory]::CreateDirectory($Folder)
    $tmp=Join-Path $Folder ('.Store_'+[guid]::NewGuid().ToString('N'))
    [void][IO.Directory]::CreateDirectory($tmp)
    try {
        $params=@('download','--id',$script:ProductId,'--exact','--source','msstore','--architecture',$TargetArchitecture,
            '--skip-license','--skip-dependencies','--disable-interactivity','--download-directory',$tmp)
        Invoke-CPWinGet -Arguments $params
        $files=@(Get-ChildItem -LiteralPath $tmp -File -Recurse | Where-Object {$_.Extension -in $script:Extensions})
        foreach ($file in $files) {
            foreach ($pkg in $matching) {
                if ($file.Extension -ne $pkg.Extension) { continue }
                $row=[pscustomobject]@{
                    Provider='WinGet'; PackageName=$script:PackageName; PublisherId='8wekyb3d8bbwe'; Version=$pkg.Version
                    Architecture=$pkg.Architecture; Extension=$pkg.Extension; DigestAlgorithm='SHA256'; Digest=$pkg.Digest
                    ReleaseChannel='Retail'; MaxDownloadSize=$pkg.MaxDownloadSize
                }
                try { $null=Assert-CPPackage -Path $file.FullName -Candidate $row -TargetArchitecture $TargetArchitecture }
                catch { continue }
                $dest=Join-Path $Folder (Get-CPPackageFileName $row)
                Move-Item -LiteralPath $file.FullName -Destination $dest -Force -ErrorAction Stop
                return (New-CPResult -Status 'Downloaded' -Candidate $row -Path $dest -Folder $Folder)
            }
        }
        throw "WinGet did not supply the exact Store package for $Wanted."
    } finally { Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue }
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
    if ($TargetArchitecture -ne $native) { throw "Installation requires the native Windows architecture ($native). Select -Architecture $native." }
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

function Get-CPOfferView {
    param($Candidate,[string]$Latest)
    $k=($Candidate.Provider,$Candidate.UpdateID,$Candidate.Revision,$Candidate.Digest,$Candidate.FileName -join '|')
    $modes=if ($Candidate.Provider -eq 'SFS') { 'Latest' } else { @($Candidate.Origins.Mode | Select-Object -Unique) -join ', ' }
    $builds=if ($Candidate.Provider -eq 'SFS') { $Candidate.OSVersion } else { @($Candidate.Origins.Build | Select-Object -Unique) -join ', ' }
    [pscustomobject]@{
        Version=$Candidate.Version
        Provider=$Candidate.Provider
        Query=$modes
        Architecture=$Candidate.Architecture
        OSVersion=$builds
        Recommended=$(if ($Candidate.Version -eq $Latest) { 'Latest' } else { '' })
        UpdateID=$Candidate.UpdateID
        Revision=$Candidate.Revision
        FileName=$Candidate.FileName
        OfferKey=$k
    }
}

function Get-CPStoredApp {
    param([string]$Folder,[object[]]$Candidates,[object[]]$CatalogPackages,[string]$Wanted,[string]$Arch)
    $pool=@($Candidates)
    if (!$pool.Count) {
        foreach ($p in $CatalogPackages) {
            if ($p.Version -ne $Wanted -or $p.DigestAlgorithm -ne 'SHA256') { continue }
            $pool+=[pscustomobject]@{
                PackageName=$script:PackageName;IsCompanyPortal=$true;Provider='Catalog';PublisherId='8wekyb3d8bbwe'
                Version=$Wanted;Digest=$p.Digest;DigestAlgorithm='SHA256';Architecture=$p.Architecture
                Extension=$p.Extension;ReleaseChannel='Retail'
            }
        }
    }
    if (!$pool.Count) { throw "The Store did not supply a digest for $Wanted. Cannot verify local files." }
    $existing=Find-CPExisting -Folder $Folder -Candidates $pool -TargetArchitecture $Arch
    if (!$existing) { return New-CPResult -Status 'UpdateAvailable' -Candidate $pool[0] -Path '' -Folder $Folder }
    New-CPResult -Status 'Current' -Candidate $existing.Candidate -Path $existing.Path -Folder $Folder
}

function Invoke-CPStoreOperation {
    [CmdletBinding()]
    param(
        [ValidateSet('Scan','Download','Check','Resolve','Install','Update')][string]$Action,
        [string]$DownloadFolder,[string]$Architecture,[string]$Market,[string]$OSVersion,
        [string]$Version='Latest',[string]$OfferKey='',
        [bool]$IncludeDependencies=$false,[bool]$Force=$false,[bool]$ForceClose=$false,
        [bool]$RequireComplete=$false,[bool]$CurrentOSOnly=$false,[bool]$HttpsOnly=$false,
        [string]$DownloadMethod='Auto',[int]$DownloadTimeoutSec=900,[bool]$ForWindow=$false
    )
    $ErrorActionPreference='Stop'
    $script:TargetWindowsVersion=[version]$OSVersion
    if ($script:TargetWindowsVersion.Major -ne 10) { throw 'Specify a Windows target such as -OSVersion 10.0.26100.0.' }
    $deploy=$Action -in @('Install','Update')
    if ($deploy) { Assert-CPInstallContext $Architecture; $IncludeDependencies=$true }
    $beforeTls=[Net.ServicePointManager]::SecurityProtocol
    try {
        if ($PSVersionTable.PSEdition -eq 'Desktop') {
            [Net.ServicePointManager]::SecurityProtocol=$beforeTls -bor [Net.SecurityProtocolType]::Tls12
        }
        Write-Verbose "Company Portal Downloader $script:Release. Retail $Market, $Architecture. Transfer method $DownloadMethod."
        Write-Progress -Id 4 -Activity 'Microsoft Store' -Status 'Checking acquisition, update and catalog versions' -PercentComplete -1
        try { $scan=Invoke-CPScan -StoreMarket $Market.ToUpperInvariant() -Arch $Architecture -Build $OSVersion }
        finally { Write-Progress -Id 4 -Activity 'Microsoft Store' -Completed }
        $info=$scan.Summary
        Write-Verbose ("Catalog {0}. SFS {1}. FE3 {2}." -f (Format-CPVersions $info.CatalogVersions),(Format-CPVersions $info.SfsVersions),(Format-CPVersions $info.Fe3Versions))
        if (!$info.IsComplete) {
            $problems=@($info.Diagnostics | Where-Object {$_.Status -ne 'OK'} | ForEach-Object {"$($_.Source) $($_.Query) $($_.OSVersion) $($_.Status)"})
            if ($info.HigherUnresolvedNames.Count) { $problems+="Unresolved file names for $($info.HigherUnresolvedNames -join ', ')" }
            $message="Partial Store scan. $($info.CatalogStatus). "+($problems -join '. ')
            if ($RequireComplete) { throw $message }
            Write-Warning $message
        }
        if ($Action -eq 'Scan') { return $info }
        if (!$info.ObservedVersions.Count) { throw "No matching Company Portal packages returned by Microsoft. $($info.CatalogStatus). See the scan results for details." }
        $wanted=$info.HighestObservedVersion
        if ($Version -ne 'Latest') {
            if ($Version -notmatch '^[0-9]{1,5}(\.[0-9]{1,5}){3}$') { throw 'Enter Latest or a four part version.' }
            $wanted=([version]$Version).ToString()
            if ($wanted -notin $info.ObservedVersions) {
                throw "Company Portal $wanted is absent from this Store scan. Microsoft returned $(Format-CPVersions $info.ObservedVersions)."
            }
        } elseif ($info.HigherUnresolvedNames.Count -and [version]$info.HigherUnresolvedNames[0] -gt [version]$wanted) {
            throw "Microsoft returned a newer Company Portal name ($($info.HigherUnresolvedNames[0])) without usable package details. No older package was saved."
        }
        # Limit the retry pool to the requested version and, when selected, the exact Store offer.
        $pool=@($scan.Candidates | Where-Object { $_.Version -eq $wanted })
        if ($OfferKey) {
            $pool=@($pool | Where-Object { (Get-CPOfferView -Candidate $_ -Latest $wanted).OfferKey -ceq $OfferKey })
            if (!$pool.Count) { throw 'The selected offer changed or expired. Scan the Store and select a current offer.' }
        }
        if ($Action -eq 'Resolve') {
            if (!$pool.Count) { throw 'No direct Store offer is available for this package.' }
            $urls=@(Get-CPFileLocations -Candidate $pool[0] -IssuedOnly)
            if (!$urls.Count) { throw 'No matching Microsoft link was returned.' }
            return [pscustomobject]@{Version=$wanted;Url=$urls[0]}
        }
        $folder=Get-CPFullPath $DownloadFolder
        $check=($Action -eq 'Check')
        if ($check) {
            $result=Get-CPStoredApp -Folder $folder -Candidates $pool -CatalogPackages $scan.Catalog.CatalogPackages -Wanted $wanted -Arch $Architecture
        } else {
            try {
                if (!$pool.Count) { throw "The catalog lists $wanted but direct download offers do not include it." }
                $result=Save-CPPackage -Folder $folder -Candidates $pool -TargetArchitecture $Architecture -Redownload $Force
            } catch {
                $why=$_.Exception.Message
                if ($OfferKey) { throw }
                if ($HttpsOnly) { throw "$why WinGet fallback is disabled in HTTPS only mode." }
                if (!@($scan.Catalog.CatalogPackages | Where-Object {$_.Version -eq $wanted -and $_.DigestAlgorithm -eq 'SHA256'}).Count) { throw }
                Write-Verbose "$why Trying the same version via WinGet msstore."
                try { $result=Save-CPStoreFallback -Folder $folder -Packages $scan.Catalog.CatalogPackages -TargetArchitecture $Architecture -Wanted $wanted }
                catch { throw "$why $($_.Exception.Message) No lower version was substituted." }
            }
        }
        $deps=@(); $depStatus='NotRequested'; $deployment=$null
        if ($IncludeDependencies) {
            $depStatus='NotChecked'
            if ($result.Verified) {
                $deps=@(Save-CPDependencySet -AppPath $result.FilePath -Folder $folder -TargetArchitecture $Architecture -Pool $scan.Dependencies -Redownload $Force -OnlyCheck $check)
                if (@($deps | Where-Object {!$_.Verified}).Count) { $depStatus='Incomplete'; $result.Status='UpdateAvailable' }
                else { $depStatus='Complete' }
            }
        }
        if ($deploy) {
            if (!$result.Verified -or $depStatus -ne 'Complete') { throw 'Verification incomplete. Installation was not attempted.' }
            $deployment=Install-CPDownloadedPackage -Result $result -Dependencies $deps -TargetArchitecture $Architecture -UpdateOnly ($Action -eq 'Update') -CloseApp $ForceClose
        }
        $outcome=[pscustomobject]@{
            Name=$result.Name; Version=$result.Version; Status=$result.Status; Provider=$result.Provider
            DownloadMethod=$(if (!$result.Verified) {'None'} elseif ($check -or $result.Status -eq 'Current') {'Existing'} elseif ($result.Provider -eq 'WinGet') {'WinGet'} else {$result.DownloadMethod})
            DeliveryHost=$result.DeliveryHost; FilePath=$result.FilePath; Verified=$result.Verified
            SHA256=$(if ($result.Verified) { (Get-FileHash -LiteralPath $result.FilePath -Algorithm SHA256).Hash })
            Architecture=$Architecture; Market=$info.Market; Channel='Retail'; IsComplete=$info.IsComplete
            CatalogVersions=$info.CatalogVersions; Fe3Versions=$info.Fe3Versions; SfsVersions=$info.SfsVersions
            DependencyStatus=$depStatus; Dependencies=$deps
            DependencyPaths=@($deps | Where-Object {$_.Verified} | ForEach-Object {$_.FilePath} | Sort-Object -Unique)
            InstallStatus=$(if ($deployment) { $deployment.Status } else { 'NotRequested' }); Deployment=$deployment
            ScannedAtUtc=$info.ScannedAtUtc
        }
        if ($ForWindow) { $outcome | Add-Member -NotePropertyName Scan -NotePropertyValue $info }
        $outcome
    } finally {
        if ($PSVersionTable.PSEdition -eq 'Desktop') { [Net.ServicePointManager]::SecurityProtocol=$beforeTls }
    }
}

function Get-CPSecurityInfo {
    # Diagnostics only. Do not remove alternate data streams or change policy.
    $policy = 'Unknown'
    $scopes = 'Unavailable'
    try {
        $policy = [string](Get-ExecutionPolicy -ErrorAction Stop)
        $scopes = ((Get-ExecutionPolicy -List -ErrorAction Stop | ForEach-Object {
            '{0}={1}' -f $_.Scope,$_.ExecutionPolicy
        }) -join '; ')
    } catch { $scopes = "Unavailable: $($_.Exception.Message)" }
    $zone = 'Unknown'
    try {
        $streams = @(Get-Item -LiteralPath $script:SelfPath -Stream * -ErrorAction Stop)
        if ($streams.Stream -contains 'Zone.Identifier') {
            $lines = @(Get-Content -LiteralPath $script:SelfPath -Stream Zone.Identifier -ErrorAction Stop)
            $zoneLine = @($lines | Where-Object { $_ -match '^ZoneId=\d+$' } | Select-Object -First 1)
            $zone = if ($zoneLine.Count) { [string]$zoneLine[0] } else { 'Zone.Identifier present; ZoneId unavailable' }
        } else { $zone = 'No Zone.Identifier stream found' }
    } catch { $zone = "Unavailable: $($_.Exception.Message)" }
    [pscustomobject]@{
        PowerShellVersion = [string]$PSVersionTable.PSVersion
        Host = $Host.Name
        EffectivePolicy = $policy
        PolicyScopes = $scopes
        LanguageMode = [string]$ExecutionContext.SessionState.LanguageMode
        ApartmentState = [string][Threading.Thread]::CurrentThread.GetApartmentState()
        ScriptPath = $script:SelfPath
        ScriptZone = $zone
    }
}

function Protect-CPUiMessage([string]$Message) {
    # Never include temporary delivery link query strings in GUI messages or logs.
    $Message -replace '(?i)(https?://[^\s?]+)\?[^\s]+', '$1?[redacted]'
}

function Write-CPUiLog([string]$Message) {
    $Message=Protect-CPUiMessage $Message
    $script:LogBox.AppendText("[$(Get-Date -Format 'HH:mm:ss')] $Message`r`n")
    $script:LogBox.ScrollToEnd()
}

$script:Xaml = @'
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"
        xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Company Portal Downloader 7.0.0" Height="835" Width="1150"
        MinHeight="440" MinWidth="770" WindowStartupLocation="CenterScreen"
        Background="#F3F6FA" Foreground="#172B46" FontFamily="Segoe UI" FontSize="13">
    <Window.Resources>
        <Style TargetType="Button">
            <Setter Property="Padding" Value="12,6"/>
            <Setter Property="MinHeight" Value="32"/>
            <Setter Property="Margin" Value="0,0,8,0"/>
            <Setter Property="Background" Value="#FFFFFF"/>
            <Setter Property="BorderBrush" Value="#B8C5D5"/>
        </Style>
        <Style TargetType="ComboBox">
            <Setter Property="Padding" Value="6,5"/>
            <Setter Property="MinHeight" Value="30"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
        </Style>
        <Style TargetType="TextBox">
            <Setter Property="Padding" Value="7,5"/>
            <Setter Property="MinHeight" Value="30"/>
            <Setter Property="VerticalContentAlignment" Value="Center"/>
            <Setter Property="BorderBrush" Value="#B8C5D5"/>
        </Style>
        <Style x:Key="Caption" TargetType="TextBlock">
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="VerticalAlignment" Value="Center"/>
        </Style>
        <Style x:Key="Card" TargetType="Border">
            <Setter Property="Background" Value="White"/>
            <Setter Property="CornerRadius" Value="7"/>
            <Setter Property="BorderBrush" Value="#DCE4EF"/>
            <Setter Property="BorderThickness" Value="1"/>
            <Setter Property="Padding" Value="14,12"/>
            <Setter Property="Margin" Value="0,0,0,10"/>
        </Style>
        <Style x:Key="Metric" TargetType="TextBlock">
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="FontSize" Value="17"/>
            <Setter Property="Margin" Value="0,3,0,0"/>
            <Setter Property="TextTrimming" Value="CharacterEllipsis"/>
        </Style>
        <Style x:Key="Primary" TargetType="Button" BasedOn="{StaticResource {x:Type Button}}">
            <Setter Property="Background" Value="#155CB9"/>
            <Setter Property="Foreground" Value="White"/>
            <Setter Property="FontWeight" Value="SemiBold"/>
            <Setter Property="Template">
                <Setter.Value>
                    <ControlTemplate TargetType="Button">
                        <Border Name="Surface" CornerRadius="4" Background="{TemplateBinding Background}" Padding="{TemplateBinding Padding}">
                            <ContentPresenter VerticalAlignment="Center" HorizontalAlignment="Center" RecognizesAccessKey="True"/>
                        </Border>
                        <ControlTemplate.Triggers>
                            <Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Surface" Property="Background" Value="#094A99"/></Trigger>
                            <Trigger Property="IsPressed" Value="True"><Setter TargetName="Surface" Property="Background" Value="#003A7F"/></Trigger>
                            <Trigger Property="IsEnabled" Value="False"><Setter TargetName="Surface" Property="Background" Value="#78899E"/></Trigger>
                        </ControlTemplate.Triggers>
                    </ControlTemplate>
                </Setter.Value>
            </Setter>
        </Style>
    </Window.Resources>
    <ScrollViewer VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Disabled" HorizontalContentAlignment="Stretch" VerticalContentAlignment="Stretch">
        <Grid Margin="18,14">
            <Grid.RowDefinitions>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="Auto"/>
                <RowDefinition Height="*" MinHeight="174"/>
                <RowDefinition Height="155"/>
            </Grid.RowDefinitions>
            <DockPanel Grid.Row="0" Margin="0,0,0,12">
                <StackPanel DockPanel.Dock="Right" Orientation="Horizontal" VerticalAlignment="Center">
                    <TextBlock Text="Microsoft Store   /   Retail     " Foreground="#56657A" VerticalAlignment="Center"/>
                    <TextBox x:Name="ProductIdBox" Text="9WZDNCRFJ3PZ" IsReadOnly="True" AutomationProperties.Name="Product ID" Foreground="#405676" Background="Transparent" BorderThickness="0"/>
                </StackPanel>
                <TextBlock Text="Company Portal Downloader" FontSize="23" FontWeight="SemiBold" VerticalAlignment="Center"/>
            </DockPanel>
            <Border Style="{StaticResource Card}" Grid.Row="1">
                <StackPanel>
                    <Grid>
                        <Grid.ColumnDefinitions>
                            <ColumnDefinition Width="1.25*"/><ColumnDefinition Width="1.3*"/>
                            <ColumnDefinition Width="*"/><ColumnDefinition Width="0.7*"/>
                            <ColumnDefinition Width="Auto"/>
                        </Grid.ColumnDefinitions>
                        <StackPanel Grid.Column="0" Margin="0,0,12,0">
                            <TextBlock Text="Version" Style="{StaticResource Caption}" Margin="0,0,0,5"/>
                            <ComboBox x:Name="VersionBox" IsEditable="True" IsTextSearchEnabled="False" Text="Latest" AutomationProperties.Name="Version"
                                      ToolTip="Enter an exact version or select Latest. Latest checks Microsoft again before saving.">
                                <ComboBoxItem Content="Latest"/>
                            </ComboBox>
                        </StackPanel>
                        <StackPanel Grid.Column="1" Margin="0,0,12,0">
                            <TextBlock Text="Windows target" Style="{StaticResource Caption}" Margin="0,0,0,5"/>
                            <TextBox x:Name="BuildBox" IsReadOnly="True" Foreground="#405676" Background="#F4F7FA" AutomationProperties.Name="Windows version"/>
                        </StackPanel>
                        <StackPanel Grid.Column="2" Margin="0,0,12,0">
                            <TextBlock Text="Architecture" Style="{StaticResource Caption}" Margin="0,0,0,5"/>
                            <ComboBox x:Name="ArchitectureBox" SelectedIndex="0" AutomationProperties.Name="Architecture">
                                <ComboBoxItem Content="x64"/><ComboBoxItem Content="x86"/><ComboBoxItem Content="arm64"/>
                            </ComboBox>
                        </StackPanel>
                        <StackPanel Grid.Column="3" Margin="0,0,12,0">
                            <TextBlock Text="Market" Style="{StaticResource Caption}" Margin="0,0,0,5"/>
                            <TextBox x:Name="MarketBox" Text="NL" CharacterCasing="Upper" MaxLength="2" AutomationProperties.Name="Market"/>
                        </StackPanel>
                        <Button x:Name="PublicQueryButton" Grid.Column="4" Content="Scan Store" Margin="0" MinWidth="110" VerticalAlignment="Bottom"
                                ToolTip="Check Microsoft Store and Windows Update for versions offered to this device profile."/>
                    </Grid>
                    <Grid Margin="0,8,0,0">
                        <Grid.ColumnDefinitions><ColumnDefinition Width="106"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                        <TextBlock Text="Save to" Style="{StaticResource Caption}"/>
                        <TextBox x:Name="FolderBox" Grid.Column="1" Margin="0,0,8,0" AutomationProperties.Name="Download folder"/>
                        <Button x:Name="BrowseButton" Grid.Column="2" Content="Browse..." Margin="0"/>
                    </Grid>
                    <WrapPanel Margin="0,10,0,0">
                        <CheckBox x:Name="CurrentOnlyBox" Content="Current Windows build only" Margin="0,0,18,3" ToolTip="Omit the second acquisition check for Windows build 22631."/>
                        <CheckBox x:Name="CompleteBox" Content="Require a complete scan" Margin="0,0,18,3" ToolTip="Stop if a Store request fails."/>
                        <CheckBox x:Name="HttpsBox" Content="HTTPS only" Margin="0,0,18,3" ToolTip="Disable HTTP file delivery and WinGet fallback."/>
                        <CheckBox x:Name="ForceBox" Content="Download again" Margin="0,0,0,3" ToolTip="Replace the file after the new copy is verified."/>
                    </WrapPanel>
                </StackPanel>
            </Border>
            <Border Grid.Row="2" Style="{StaticResource Card}">
                <StackPanel>
                    <WrapPanel Orientation="Horizontal">
                        <StackPanel Orientation="Horizontal" Margin="0,0,20,7">
                            <TextBlock Text="Action" Margin="0,0,8,0" Style="{StaticResource Caption}"/>
                            <ComboBox x:Name="DeploymentBox" Width="195" SelectedIndex="0" AutomationProperties.Name="Deployment action">
                                <ComboBoxItem Content="Download only" Tag="Download"/>
                                <ComboBoxItem Content="Install or update" Tag="Install"/>
                                <ComboBoxItem Content="Update existing app only" Tag="Update"/>
                            </ComboBox>
                        </StackPanel>
                        <StackPanel Orientation="Horizontal" Margin="0,0,20,7">
                            <TextBlock Text="Method" Margin="0,0,8,0" Style="{StaticResource Caption}"/>
                            <ComboBox x:Name="DownloadMethodBox" Width="105" SelectedIndex="0" AutomationProperties.Name="Download method">
                                <ComboBoxItem Content="Auto" Tag="Auto"/>
                                <ComboBoxItem Content="HttpClient" Tag="HttpClient"/>
                                <ComboBoxItem Content="Curl" Tag="Curl"/>
                            </ComboBox>
                        </StackPanel>
                        <CheckBox x:Name="IncludeDependenciesBox" Content="Include dependencies" IsChecked="True" Margin="0,0,20,7" VerticalAlignment="Center"
                                  ToolTip="Uncheck to save just the bundle. Installation and updates require dependencies."/>
                        <CheckBox x:Name="ForceCloseBox" Content="Close Company Portal if needed" VerticalAlignment="Center" Margin="0,0,0,7"/>
                    </WrapPanel>
                    <WrapPanel Margin="0,3,0,0">
                        <Button x:Name="DownloadRecommendedButton" Content="Download latest" Style="{StaticResource Primary}" Margin="0,0,8,5" ToolTip="Use the Version box and check the Store again."/>
                        <Button x:Name="DownloadSelectedButton" Content="Get selected" IsEnabled="False" Margin="0,0,8,5" ToolTip="Use the highlighted offer, even when the Version box says Latest."/>
                        <Button x:Name="CheckButton" Content="Check folder" Margin="0,0,8,5" ToolTip="Check for the requested version without downloading anything."/>
                        <Button x:Name="CopyUrlButton" Content="Copy fresh URL" ToolTip="Copy a temporary link for the selected offer. Do not share the link." IsEnabled="False" Margin="0,0,8,5"/>
                        <Button x:Name="ExportJsonButton" Content="Export scan" IsEnabled="False" Margin="0,0,8,5"/>
                        <Button x:Name="OpenFolderButton" Content="Open folder" Margin="0,0,0,5"/>
                    </WrapPanel>
                    <Grid Margin="0,5,0,0">
                        <Grid.ColumnDefinitions><ColumnDefinition Width="1.2*"/><ColumnDefinition Width="*"/><ColumnDefinition Width="Auto"/></Grid.ColumnDefinitions>
                        <TextBlock x:Name="StatusText" Text="Ready" VerticalAlignment="Center" Foreground="#405676" Margin="0,0,12,0" TextTrimming="CharacterEllipsis"/>
                        <ProgressBar x:Name="ProgressBar" Grid.Column="1" Height="7" Minimum="0" Maximum="100"/>
                        <TextBlock x:Name="ProgressText" Grid.Column="2" Margin="8,0,0,0" VerticalAlignment="Center"/>
                    </Grid>
                </StackPanel>
            </Border>
            <Border Grid.Row="3" Style="{StaticResource Card}" Padding="0">
                <Grid>
                    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
                    <UniformGrid Rows="1" Columns="6" Margin="12,10,8,12">
                        <StackPanel Margin="0,0,4,0">
                            <TextBlock Text="Installed" Foreground="#526682" FontSize="12" TextTrimming="CharacterEllipsis"/>
                            <TextBlock x:Name="InstalledVersionText" Style="{StaticResource Metric}" Text="Checking"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,4,0">
                            <TextBlock Text="Latest observed" Foreground="#526682" FontSize="12" TextTrimming="CharacterEllipsis"/>
                            <TextBlock x:Name="ResolvedVersionText" Style="{StaticResource Metric}" Text="Pending" Foreground="#155CB9"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,4,0">
                            <TextBlock Text="FE3 acquisition" Foreground="#526682" FontSize="12" TextTrimming="CharacterEllipsis"/>
                            <TextBlock x:Name="AcquisitionText" Style="{StaticResource Metric}" Text="Pending"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,4,0">
                            <TextBlock Text="FE3 update" Foreground="#526682" FontSize="12" TextTrimming="CharacterEllipsis"/>
                            <TextBlock x:Name="UpdateText" Style="{StaticResource Metric}" Text="Pending"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,4,0">
                            <TextBlock Text="Store files (SFS)" Foreground="#526682" FontSize="12" TextTrimming="CharacterEllipsis"/>
                            <TextBlock x:Name="FilesText" Style="{StaticResource Metric}" Text="Pending"/>
                        </StackPanel>
                        <StackPanel Margin="0,0,4,0">
                            <TextBlock Text="Catalog" Foreground="#526682" FontSize="12" TextTrimming="CharacterEllipsis"/>
                            <TextBlock x:Name="CatalogText" Style="{StaticResource Metric}" Text="Pending"/>
                        </StackPanel>
                    </UniformGrid>
                    <DataGrid Grid.Row="1" x:Name="PackageGrid" AutoGenerateColumns="False" IsReadOnly="True" SelectionMode="Single" SelectionUnit="FullRow"
                              GridLinesVisibility="Horizontal" HeadersVisibility="Column" CanUserAddRows="False" CanUserDeleteRows="False" MaxHeight="440" MinHeight="108" RowHeight="28" ColumnHeaderHeight="30" CanUserReorderColumns="True"
                              BorderThickness="0" RowHeaderWidth="0" AlternatingRowBackground="#F4F7FA" AutomationProperties.Name="Store results">
                        <DataGrid.Columns>
                            <DataGridTextColumn Header="Version" Binding="{Binding Version}" Width="115"/>
                            <DataGridTextColumn Header="Source" Binding="{Binding Provider}" Width="78"/>
                            <DataGridTextColumn Header="Request" Binding="{Binding Query}" Width="154"/>
                            <DataGridTextColumn Header="Status" Binding="{Binding Recommended}" Width="89"/>
                            <DataGridTextColumn Header="Package CPU" Binding="{Binding Architecture}" Width="108"/>
                            <DataGridTextColumn Header="Windows target" Binding="{Binding OSVersion}" Width="222"/>
                            <DataGridTextColumn Header="Update ID" Binding="{Binding UpdateID}" Width="*" MinWidth="275"/>
                            <DataGridTextColumn Header="Package file" Binding="{Binding FileName}" Width="SizeToCells" MinWidth="220"/>
                        </DataGrid.Columns>
                    </DataGrid>
                </Grid>
            </Border>
            <Border Grid.Row="4" Background="#111F34" CornerRadius="7" Padding="12">
                <Grid>
                    <Grid.RowDefinitions><RowDefinition Height="Auto"/><RowDefinition Height="*"/></Grid.RowDefinitions>
                    <TextBlock Text="Scan and download log" Foreground="White" FontWeight="SemiBold" Margin="0,0,0,6"/>
                    <TextBox x:Name="LogBox" Grid.Row="1" Background="#111F34" Foreground="#E0EAFB" BorderThickness="0" Padding="0" VerticalContentAlignment="Top"
                             FontFamily="Consolas" FontSize="12" IsReadOnly="True" TextWrapping="NoWrap" AutomationProperties.Name="Scan and download log"
                             VerticalScrollBarVisibility="Auto" HorizontalScrollBarVisibility="Auto"/>
                </Grid>
            </Border>
        </Grid>
    </ScrollViewer>
</Window>
'@

# The window runs the same Store operation in an isolated runspace.
# Only this script's named backend functions and constants are needed there.
# User inputs are always parameter values, never parsed as PowerShell.
function New-CPWorkerRunspace {
    $state=[System.Management.Automation.Runspaces.InitialSessionState]::CreateDefault()
    $state.LanguageMode=$ExecutionContext.SessionState.LanguageMode
    $functionNames=@(
        'Get-CPDefaultFolder','Get-CPFullPath','Get-CPOsVersion','Get-CPDeviceAttributes',
        'Expand-CPTemplate','Invoke-CPRest','ConvertTo-CPXml','Get-CPRetailCatalog',
        'Get-CPRevisionKey','Get-CPUpdateIdentity','Get-CPDigestAlgorithm','ConvertFrom-CPMetadata',
        'Sort-CPCandidates','Get-CPProbe','Format-CPVersions','Get-CPVersions',
        'Get-CPProblem','Invoke-CPScan','Test-CPMicrosoftUrl','Get-CPDeliveryUrls',
        'Get-CPTransferProblem','Get-CPFileLocations','Get-CPFileDigest','Get-CPPublisherId',
        'Read-CPZipXml','Get-CPManifestData','Get-CPBundleNodes','Read-CPPackageIdentity',
        'Read-CPPackagePayloads','Assert-CPPackage','Get-CPPackageFileName','Find-CPExisting',
        'New-CPResult','Get-CPTransferRemaining','Wait-CPTransferTask','Get-CPRedirectUrl',
        'Write-CPTransferProgress','Invoke-CPHttpTransfer','Get-CPCurlPath','Invoke-CPCurlTransfer',
        'Invoke-CPFileTransfer','Save-CPPackage','Get-CPDependencyCandidates','Save-CPDependencySet',
        'Get-CPNativeArchitecture','Invoke-CPSfsRequest','Get-CPSfsHttpsUrl','Get-CPSfsCandidates',
        'Get-CPSfsFileLocations','Invoke-CPWinGet','Save-CPStoreFallback','Initialize-CPAppx',
        'Assert-CPInstallContext','Get-CPInstalled','Install-CPDownloadedPackage','Get-CPOfferView',
        'Get-CPStoredApp','Invoke-CPStoreOperation'
    )
    foreach ($name in $functionNames) {
        $definition=(Get-Item -LiteralPath ("Function:\$name") -ErrorAction Stop).Definition
        $entry=[System.Management.Automation.Runspaces.SessionStateFunctionEntry]::new($name,$definition)
        $state.Commands.Add($entry)
    }
    foreach ($name in @('Release','ProductId','PackageName','PackageFamily','Extensions','CookieURL','SoapHeaders','Locale','Sku','CookieXML','WUIDReqXML','FE3ReqXML','AcquireXML')) {
        $value=(Get-Variable -Scope Script -Name $name -ErrorAction Stop).Value
        $state.Variables.Add([System.Management.Automation.Runspaces.SessionStateVariableEntry]::new($name,$value,'Company Portal Store setting'))
    }
    $space=[System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspace($state)
    try {
        $space.ApartmentState=[Threading.ApartmentState]::STA
        $space.ThreadOptions=[System.Management.Automation.Runspaces.PSThreadOptions]::ReuseThread
        $space.Open()
        return $space
    } catch { $space.Dispose(); throw }
}

function New-CPWorkerCommand {
    param($Space,[hashtable]$Options)
    $runner=[PowerShell]::Create()
    try {
        $runner.Runspace=$Space
        [void]$runner.AddCommand('Invoke-CPStoreOperation').AddParameters($Options)
        return $runner
    } catch { $runner.Dispose(); throw }
}

function Show-CPUiError([string]$Message) {
    $message=Protect-CPUiMessage $Message
    Write-CPUiLog "Failed. $message"
    $script:StatusText.Text='Operation failed. See the log.'
    [void][System.Windows.MessageBox]::Show($script:Window,$message,'Company Portal Downloader','OK','Error')
}

function Get-CPUiVersion {
    $requested=$script:VersionBox.Text.Trim()
    if (!$requested -or $requested -eq 'Latest') { return 'Latest' }
    if ($requested -notmatch '^[0-9]{1,5}(\.[0-9]{1,5}){3}$') { throw 'Enter Latest or a four part version.' }
    ([version]$requested).ToString()
}

function Get-CPUiSettings {
    param([string]$Action,[switch]$Selected)
    $m=$script:MarketBox.Text.Trim().ToUpperInvariant()
    if ($m -notmatch '^[A-Z]{2}$') { throw 'Use the two letter Store market code, such as NL.' }
    $arch=[string]$script:ArchitectureBox.SelectedItem.Content
    if ($arch -notin @('x64','x86','arm64')) { throw 'Select an architecture.' }
    $requested='Latest'; $key=''
    if ($Selected) {
        $row=$script:PackageGrid.SelectedItem
        if (!$script:UiScan -or !$row -or !$row.OfferKey) { throw 'Select a Store offer from the results first.' }
        $requested=[string]$row.Version; $key=[string]$row.OfferKey
    } elseif ($Action -ne 'Scan') { $requested=Get-CPUiVersion }
    $folder=if ($Action -notin @('Scan','Resolve')) { Get-CPFullPath $script:FolderBox.Text } else { '' }
    $deploy=$Action -in @('Install','Update')
    if ($deploy -and $arch -ne (Get-CPNativeArchitecture)) { throw 'Choose the native Windows architecture to install or update for this user.' }
    @{
        Action=$Action;Market=$m;Architecture=$arch;OSVersion=$script:BuildBox.Text
        Version=$requested;OfferKey=$key;DownloadFolder=$folder;ForWindow=$true
        IncludeDependencies=($deploy -or [bool]$script:IncludeDependenciesBox.IsChecked)
        Force=($Action -ne 'Check' -and [bool]$script:ForceBox.IsChecked)
        ForceClose=($deploy -and [bool]$script:ForceCloseBox.IsChecked)
        CurrentOSOnly=[bool]$script:CurrentOnlyBox.IsChecked;RequireComplete=[bool]$script:CompleteBox.IsChecked
        DownloadMethod=[string]$script:DownloadMethodBox.SelectedItem.Tag
        HttpsOnly=[bool]$script:HttpsBox.IsChecked;DownloadTimeoutSec=$script:DownloadTimeoutSec
        Verbose=$true
    }
}

function Update-CPUiButtons {
    $idle=$null -eq $script:UiWorker
    foreach ($name in @('PublicQueryButton','ArchitectureBox','VersionBox','MarketBox','FolderBox','BrowseButton','PackageGrid',
        'DeploymentBox','DownloadMethodBox','CurrentOnlyBox','CompleteBox','HttpsBox','ForceBox','CheckButton','OpenFolderButton','DownloadRecommendedButton')) {
        (Get-Variable -Name $name -Scope Script).Value.IsEnabled=$idle
    }
    $mode=[string]$script:DeploymentBox.SelectedItem.Tag
    $deploy=$mode -in @('Install','Update')
    if ($deploy) { $script:IncludeDependenciesBox.IsChecked=$true }
    $script:IncludeDependenciesBox.IsEnabled=($idle -and !$deploy)
    $script:ForceCloseBox.IsEnabled=($idle -and $deploy)
    $selection=($idle -and $null -ne $script:UiScan -and $null -ne $script:PackageGrid.SelectedItem)
    $script:DownloadSelectedButton.IsEnabled=$selection
    $script:CopyUrlButton.IsEnabled=$selection
    $script:ExportJsonButton.IsEnabled=($idle -and $null -ne $script:UiScan)
    $verb=if ($mode -eq 'Install') {'Install'} elseif ($mode -eq 'Update') {'Update'} else {'Download'}
    $selectionName=if (!$script:VersionBox.Text -or $script:VersionBox.Text -eq 'Latest') {'latest'} else {'version'}
    $script:DownloadRecommendedButton.Content="$verb $selectionName"
    $script:DownloadSelectedButton.Content=if ($script:PackageGrid.SelectedItem) { "$verb selected  $($script:PackageGrid.SelectedItem.Version)" } else { "$verb selected" }
}

function Reset-CPUiScan {
    if ($script:UiWorker) { return }
    $script:UiScan=$null
    $script:PackageGrid.ItemsSource=$null
    foreach ($box in @($script:AcquisitionText,$script:ResolvedVersionText,$script:UpdateText,$script:FilesText,$script:CatalogText)) {
        $box.Text='Pending'; $box.ToolTip=$null
    }
    $script:StatusText.Text='Scan the Store to refresh these results.'
    $script:ProgressBar.Value=0
    Update-CPUiButtons
}

function Set-CPUiMetric {
    param($Box,$Versions)
    $values=@(Get-CPVersions $Versions)
    $Box.Text=if ($values.Count) { [string]$values[0] } else { 'None' }
    $Box.ToolTip=Format-CPVersions $values
}

function Set-CPUiScan {
    param($Info,[string]$SelectedKey)
    $script:UiScan=$Info
    $wanted=$script:VersionBox.Text.Trim()
    if (!$wanted) { $wanted='Latest' }
    $script:VersionBox.Items.Clear()
    [void]$script:VersionBox.Items.Add('Latest')
    foreach ($v in @($Info.ObservedVersions)) { [void]$script:VersionBox.Items.Add([string]$v) }
    $script:VersionBox.Text=$wanted
    $rows=[object[]]@($Info.Offers)
    $script:PackageGrid.ItemsSource=$rows
    $highlight=if ($SelectedKey) { $rows | Where-Object {$_.OfferKey -ceq $SelectedKey} | Select-Object -First 1 }
        elseif ($wanted -eq 'Latest') { $rows | Where-Object {$_.Version -eq $Info.HighestObservedVersion} | Select-Object -First 1 }
        else { $rows | Where-Object {$_.Version -eq $wanted} | Select-Object -First 1 }
    $script:PackageGrid.SelectedItem=$highlight
    Set-CPUiMetric $script:ResolvedVersionText $Info.HighestObservedVersion
    Set-CPUiMetric $script:AcquisitionText @($rows | Where-Object {$_.Provider -eq 'FE3' -and $_.Query -match 'Acquisition'} | ForEach-Object {$_.Version})
    Set-CPUiMetric $script:UpdateText @($rows | Where-Object {$_.Provider -eq 'FE3' -and $_.Query -match 'Update'} | ForEach-Object {$_.Version})
    Set-CPUiMetric $script:FilesText $Info.SfsVersions
    Set-CPUiMetric $script:CatalogText $Info.CatalogVersions
    Write-CPUiLog "$($Info.CatalogStatus). Catalog versions $(Format-CPVersions $Info.CatalogVersions)."
    foreach ($d in $Info.Diagnostics) { Write-CPUiLog "$($d.Source) $($d.Query) | $($d.OSVersion) | $($d.Versions) | $($d.Status)" }
    $script:StatusText.Text=if (!$Info.ObservedVersions.Count) { 'No package found. See the log.' }
        elseif (!$Info.IsComplete) { 'Partial scan. See the log.' }
        elseif ($Info.CatalogAhead) { 'The newest catalog version has no direct offer.' }
        elseif ($wanted -ne 'Latest' -and $wanted -notin $Info.ObservedVersions) { "No offer for $wanted." }
        else { "Scan complete. Latest offer $($Info.HighestOfferedVersion)." }
    if ($Info.CatalogAhead) { Write-CPUiLog 'The catalog is ahead of direct offers. Latest will require the exact matching package.' }
}

function Read-CPUiStreams {
    $streams=$script:UiWorker.Streams
    foreach ($kind in @('Verbose','Warning','Progress')) {
        $records=$streams.$kind
        while ($script:UiCounts[$kind] -lt $records.Count) {
            $record=$records[$script:UiCounts[$kind]]
            $script:UiCounts[$kind]++
            if ($kind -eq 'Warning') { Write-CPUiLog "Warning. $($record.Message)"; continue }
            if ($kind -eq 'Verbose') {
                if ($record.Message -notmatch '^(Requested HTTP|Received HTTP|Content encoding|GET |POST |received [0-9]+)') {
                    Write-CPUiLog $record.Message
                }
                continue
            }
            if ($record.RecordType -eq [System.Management.Automation.ProgressRecordType]::Completed) { continue }
            $script:ProgressBar.IsIndeterminate=($record.PercentComplete -lt 0)
            if ($record.PercentComplete -ge 0) {
                $script:ProgressBar.Value=$record.PercentComplete
                $script:ProgressText.Text="$($record.PercentComplete)%"
            } else { $script:ProgressText.Text='' }
            if ($record.StatusDescription) { $script:StatusText.Text=Protect-CPUiMessage $record.StatusDescription }
        }
    }
}

function Clear-CPUiWorker {
    if ($script:UiWorker) { $script:UiWorker.Dispose() }
    $script:UiWorker=$null; $script:UiAsync=$null
    $script:ProgressBar.IsIndeterminate=$false; $script:ProgressText.Text=''
    Update-CPUiButtons
}

function Start-CPUiWorker {
    param([string]$Action,[switch]$Selected)
    if ($script:UiWorker) { return }
    try {
        $options=Get-CPUiSettings -Action $Action -Selected:$Selected
        if ($Action -in @('Install','Update')) {
            $target=if ($options.Version -eq 'Latest') {'the latest offered version'} else {"version $($options.Version)"}
            $instruction=if ($Action -eq 'Update') { "Update Company Portal to $target only if it is already installed for this Windows user?" }
                else { "Install or update Company Portal to $target for this Windows user?" }
            if ($options.ForceClose) { $instruction+="`n`nCompany Portal may be closed." }
            $choice=[System.Windows.MessageBox]::Show($script:Window,$instruction,'Company Portal deployment','YesNo','Question','No')
            if ($choice -ne [System.Windows.MessageBoxResult]::Yes) { return }
        }
        if ($Action -eq 'Scan') { Reset-CPUiScan }
        if (!$script:UiRunspace) { $script:UiRunspace=New-CPWorkerRunspace }
        $script:UiOptions=$options
        $script:UiCounts=@{Verbose=0;Warning=0;Progress=0}
        $script:UiWorker=New-CPWorkerCommand -Space $script:UiRunspace -Options $options
        $script:UiAsync=$script:UiWorker.BeginInvoke()
        $script:ProgressBar.Value=0; $script:ProgressBar.IsIndeterminate=$true
        $script:StatusText.Text='Checking Microsoft Store...'
        Write-CPUiLog "$Action | $($options.Version) | $($options.Architecture) | Retail | $($options.Market) | $($options.OSVersion)"
        Update-CPUiButtons
        $script:UiTimer.Start()
    } catch {
        $script:UiTimer.Stop()
        Clear-CPUiWorker
        Show-CPUiError $_.Exception.Message
    }
}

function Complete-CPUiWorker {
    $script:UiTimer.Stop()
    try {
        Read-CPUiStreams
        $output=@($script:UiWorker.EndInvoke($script:UiAsync))
        if ($output.Count -ne 1) { throw "Expected one result. Received $($output.Count)." }
        $result=$output[0]
        if ($script:UiOptions.Action -eq 'Scan') {
            Set-CPUiScan -Info $result
        } elseif ($script:UiOptions.Action -eq 'Resolve') {
            if (([uri]$result.Url).Scheme -eq 'http') {
                $warning='Microsoft supplied an HTTP link. A separate download will skip the checks in this script. Copy the temporary address anyway?'
                if ([System.Windows.MessageBox]::Show($script:Window,$warning,'Copy Microsoft link','YesNo','Warning','No') -ne [System.Windows.MessageBoxResult]::Yes) {
                    $script:StatusText.Text='Link was not copied.'
                    return
                }
            }
            [System.Windows.Clipboard]::SetText([string]$result.Url)
            $script:StatusText.Text="Copied a fresh link for $($result.Version)."
            Write-CPUiLog 'A temporary Microsoft link was copied to the clipboard. Files downloaded separately require separate verification.'
        } else {
            if ($result.Scan) { Set-CPUiScan -Info $result.Scan -SelectedKey $script:UiOptions.OfferKey }
            $script:StatusText.Text="$($result.Status)  $($result.Version)"
            Write-CPUiLog "$($result.Status) | $($result.Version) | $($result.Provider) | $($result.DownloadMethod)"
            if ($result.FilePath) { Write-CPUiLog $result.FilePath }
            if ($result.SHA256) { Write-CPUiLog "SHA256  $($result.SHA256)" }
            if ($result.DependencyStatus -ne 'NotRequested') { Write-CPUiLog "Dependencies  $($result.DependencyStatus)" }
            foreach ($dep in $result.Dependencies) { Write-CPUiLog "$($dep.Name) $($dep.Version) | $($dep.Status)" }
            if ($result.Deployment) {
                $script:StatusText.Text=$result.InstallStatus
                $script:InstalledVersionText.Text=if ($result.Deployment.InstalledVersion) { $result.Deployment.InstalledVersion } else { 'Not installed' }
                Write-CPUiLog "Current user deployment  $($result.InstallStatus)"
            }
            if (!$result.IsComplete) { $script:StatusText.Text+='  (partial scan)' }
        }
        $script:ProgressBar.Value=100
    } catch {
        $script:ProgressBar.Value=0
        $err=$_.Exception.GetBaseException().Message
        if ($script:UiWorker.Streams.Error.Count) { $err=$script:UiWorker.Streams.Error[0].Exception.Message }
        Show-CPUiError $err
    } finally { Clear-CPUiWorker }
}

function Show-CPWindow {
    param([string]$Folder,[string]$Build)
    if ($env:OS -ne 'Windows_NT') { throw 'The desktop window requires Windows.' }
    if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne [Threading.ApartmentState]::STA) {
        throw 'Launch the window from an STA host, such as powershell.exe -STA -File .\CompanyPortalDownloader.ps1 -UI.'
    }
    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore
    Add-Type -AssemblyName WindowsBase
    Add-Type -AssemblyName System.Windows.Forms
    $reader=New-Object System.Xml.XmlNodeReader ([xml]$script:Xaml)
    try { $script:Window=[Windows.Markup.XamlReader]::Load($reader) } finally { $reader.Dispose() }
    $workArea=[System.Windows.SystemParameters]::WorkArea
    $script:Window.Width=[math]::Min($script:Window.Width,$workArea.Width)
    $script:Window.Height=[math]::Min($script:Window.Height,$workArea.Height)
    foreach ($match in [regex]::Matches($script:Xaml,'x:Name="([A-Za-z0-9]+)"')) {
        $name=$match.Groups[1].Value
        $control=$script:Window.FindName($name)
        if (!$control) { throw "Required control $name was not found." }
        Set-Variable -Name $name -Value $control -Scope Script
    }
    $script:UiWorker=$null; $script:UiRunspace=$null; $script:UiAsync=$null; $script:UiScan=$null
    $script:FolderBox.Text=$Folder
    $script:MarketBox.Text=$script:Market.ToUpperInvariant()
    $script:BuildBox.Text=$Build
    $script:VersionBox.Text=$script:Version
    $script:IncludeDependenciesBox.IsChecked=[bool]$script:StartWithDependencies
    $script:DeploymentBox.SelectedIndex=if ($script:Install) {1} elseif ($script:Update) {2} else {0}
    $script:ForceCloseBox.IsChecked=[bool]$script:ForceClose
    $script:ForceBox.IsChecked=[bool]$script:Force
    $script:CurrentOnlyBox.IsChecked=[bool]$script:CurrentOSOnly
    $script:CompleteBox.IsChecked=[bool]$script:RequireComplete
    $script:HttpsBox.IsChecked=[bool]$script:HttpsOnly
    foreach ($item in $script:DownloadMethodBox.Items) { if ([string]$item.Tag -eq $script:DownloadMethod) { $script:DownloadMethodBox.SelectedItem=$item; break } }
    foreach ($item in $script:ArchitectureBox.Items) { if ([string]$item.Content -eq $script:Architecture) { $script:ArchitectureBox.SelectedItem=$item; break } }
    $script:UiTimer=New-Object Windows.Threading.DispatcherTimer
    $script:UiTimer.Interval=[TimeSpan]::FromMilliseconds(220)
    $script:UiTimer.Add_Tick({
        if ($script:UiWorker) {
            if ($script:UiAsync.IsCompleted) { Complete-CPUiWorker } else { Read-CPUiStreams }
        }
    })
    $script:DeploymentBox.Add_SelectionChanged({ Update-CPUiButtons })
    $script:PackageGrid.Add_SelectionChanged({ Update-CPUiButtons })
    $script:VersionBox.AddHandler([System.Windows.Controls.Primitives.TextBoxBase]::TextChangedEvent,[System.Windows.Controls.TextChangedEventHandler]{ Update-CPUiButtons })
    $script:MarketBox.Add_TextChanged({ Reset-CPUiScan })
    $script:ArchitectureBox.Add_SelectionChanged({ Reset-CPUiScan })
    $script:CurrentOnlyBox.Add_Click({ Reset-CPUiScan })
    $script:CompleteBox.Add_Click({ Reset-CPUiScan })
    $script:PublicQueryButton.Add_Click({ Start-CPUiWorker -Action Scan })
    $script:DownloadRecommendedButton.Add_Click({ Start-CPUiWorker -Action ([string]$script:DeploymentBox.SelectedItem.Tag) })
    $script:DownloadSelectedButton.Add_Click({ Start-CPUiWorker -Action ([string]$script:DeploymentBox.SelectedItem.Tag) -Selected })
    $script:CheckButton.Add_Click({ Start-CPUiWorker -Action Check })
    $script:CopyUrlButton.Add_Click({ Start-CPUiWorker -Action Resolve -Selected })
    $script:BrowseButton.Add_Click({
        $dialog=New-Object System.Windows.Forms.FolderBrowserDialog
        try {
            $dialog.Description='Choose a Company Portal download folder'
            $dialog.ShowNewFolderButton=$true
            if (Test-Path -LiteralPath $script:FolderBox.Text -PathType Container) { $dialog.SelectedPath=$script:FolderBox.Text }
            if ($dialog.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $script:FolderBox.Text=$dialog.SelectedPath }
        } catch { Show-CPUiError $_.Exception.Message } finally { $dialog.Dispose() }
    })
    $script:OpenFolderButton.Add_Click({
        try {
            $location=Get-CPFullPath $script:FolderBox.Text
            [void][IO.Directory]::CreateDirectory($location)
            Start-Process -FilePath (Join-Path $env:SystemRoot 'explorer.exe') -ArgumentList ('"'+$location+'"')
        } catch { Show-CPUiError $_.Exception.Message }
    })
    $script:ExportJsonButton.Add_Click({
        try {
            if (!$script:UiScan) { throw 'Scan the Store first.' }
            $location=Get-CPFullPath $script:FolderBox.Text
            [void][IO.Directory]::CreateDirectory($location)
            $file=Join-Path $location ('CompanyPortalScan_'+(Get-Date -Format 'yyyyMMdd_HHmmss_fff')+'.json')
            $script:UiScan | ConvertTo-Json -Depth 8 | Set-Content -LiteralPath $file -Encoding UTF8
            Write-CPUiLog "Scan saved to $file"
        } catch { Show-CPUiError $_.Exception.Message }
    })
    $script:Window.Add_Closing({
        param($sender,$eventArgs)
        if ($script:UiWorker) { $eventArgs.Cancel=$true; $script:StatusText.Text='Waiting for the current operation to finish.' }
    })
    $script:UiStarted=$false
    $script:Window.Add_ContentRendered({
        if ($script:UiStarted) { return }
        $script:UiStarted=$true
        Start-CPUiWorker -Action Scan
        try {
            Initialize-CPAppx
            $installed=Get-CPInstalled
            $script:InstalledVersionText.Text=if ($installed) { [string]$installed.Version } else { 'Not installed' }
        } catch { $script:InstalledVersionText.Text='Unknown'; Write-CPUiLog "Installed version unavailable. $($_.Exception.Message)" }
    })
    Update-CPUiButtons
    $security=Get-CPSecurityInfo
    Write-CPUiLog "Company Portal Downloader $script:Release | PowerShell $($security.PowerShellVersion) | $($security.ApartmentState) | $($security.EffectivePolicy)"
    try { [void]$script:Window.ShowDialog() }
    finally {
        $script:UiTimer.Stop()
        if ($script:UiWorker) { $script:UiWorker.Dispose() }
        if ($script:UiRunspace) { $script:UiRunspace.Dispose() }
    }
}


# Entry point
if ($SecurityInfo) { Get-CPSecurityInfo; return }
if ($Install -and $Update) { throw 'Choose either -Install or -Update.' }
if ($UI -and ($Download -or $ListVersions -or $CheckOnly)) { throw 'Choose -UI or an unattended command.' }
if ($ListVersions -and ($Download -or $Install -or $Update -or $CheckOnly -or $IncludeDependencies -or $Force)) { throw 'Use -ListVersions separately from downloading or deployment.' }
if ($CheckOnly -and ($Download -or $Install -or $Update -or $Force)) { throw 'Use -CheckOnly separately from downloading or deployment.' }
if ($ForceClose -and !$Install -and !$Update -and !$UI) { throw 'Use -ForceClose with -Install or -Update.' }
if (!$Architecture) { $Architecture=Get-CPNativeArchitecture }
$build=Get-CPOsVersion
$folderPath=Get-CPFullPath $DownloadFolder
$unattended=$Download -or $ListVersions -or $CheckOnly -or $Install -or $Update -or
    $PSBoundParameters.ContainsKey('DownloadFolder') -or $IncludeDependencies -or $Force
if ($UI -or !$unattended) {
    $script:StartWithDependencies=if ($PSBoundParameters.ContainsKey('IncludeDependencies')) {[bool]$IncludeDependencies} else {$true}
    Show-CPWindow -Folder $folderPath -Build $build
    return
}
$operation=if ($ListVersions) {'Scan'} elseif ($CheckOnly) {'Check'} elseif ($Install) {'Install'} elseif ($Update) {'Update'} else {'Download'}
$settings=@{
    Action=$operation;Architecture=$Architecture;Market=$Market;OSVersion=$build;Version=$Version
    DownloadFolder=$folderPath;IncludeDependencies=[bool]$IncludeDependencies;Force=[bool]$Force;ForceClose=[bool]$ForceClose
    RequireComplete=[bool]$RequireComplete;CurrentOSOnly=[bool]$CurrentOSOnly;HttpsOnly=[bool]$HttpsOnly
    DownloadMethod=$DownloadMethod;DownloadTimeoutSec=$DownloadTimeoutSec
}
Invoke-CPStoreOperation @settings
