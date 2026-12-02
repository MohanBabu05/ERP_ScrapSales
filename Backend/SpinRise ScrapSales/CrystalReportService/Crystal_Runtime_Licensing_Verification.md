# SAP Crystal Reports Runtime — Licensing Verification

**Prepared:** 22-Jul-2026
**Prepared by:** Abinandan (Spinrise Dev Architect), via web research against official/primary SAP sources
**Scope:** SAP Crystal Reports Runtime Engine for .NET (CRRuntime_64bit/32bit, "SAP Crystal Reports, developer version for Microsoft Visual Studio," version 13.0.4000.0 — the exact assembly version present in this environment's GAC and referenced by `CrystalReportService.csproj`)
**Purpose:** Evidence-based answer to CEO's 22-Jul condition on E-0060/T-0194 — "the SAP Crystal runtime licence position must be confirmed in writing before any client-site deployment."

---

## ⚠ Headline Finding — Read This First

**The working assumption stated in the E-0060/E-0059 email thread — "free to install and use for executing/exporting existing reports, no per-report or per-server licence" — is NOT clearly supported for Spinrise's actual deployment shape once it reaches a customer site.**

The one primary, directly-quotable SAP licensing document located (§2 below, Evidence Item 1) draws a hard line between:

- **"Client Application"** — installed fully on one end-user's machine, all report processing local. **Free to distribute**, including commercially.
- **"Server Application"** — multi-user, accessed through a middle tier (exactly what `CrystalReportService` is: React → .NET 8 API → CrystalReportService → Crystal runtime, serving every ERP user through one shared service). Distributing a Server Application to **"third party end users external to Licensee's company"** — i.e., deploying it at a customer site such as JAT or SCMTS — requires that **"the Licensee has acquired a licensed copy of Crystal Reports for each Deployment... that is Distributed."**

Independently, a second, more recent SAP Community source (Evidence Item 3) describes a **decision-tree with a "Free (D)" scenario for third parties who only ever consume PDF output** (never touch the .rpt, never get a report designer) — which is closer to Spinrise's actual usage pattern (ERP users see a Print button, get a PDF, never see the .rpt).

**These two sources are in tension and I could not resolve which one currently governs Kalsofte's specific situation.** This is not a case where I am confident enough to tell you it's free — nor confident enough to tell you it definitely costs money per deployment. See §6 Risks. This is exactly the kind of gap that needs a direct question to SAP, in writing, before any client-site deployment — consistent with what the CEO already asked for.

**What is NOT in question:** the current internal-server-only usage (172.16.16.40, T-0193's proof of concept) is unambiguously covered as free "Internal Installation" under every source found — Kalsofte's own staff, on Kalsofte's own test server, for Kalsofte's own internal development/testing purposes. Nothing here blocks continuing internal work.

---

## 1. Executive Summary

| Question | Answer | Confidence |
|---|---|---|
| Can the runtime be redistributed? | Yes, in general — but see the Client vs. Server Application distinction above. | High (primary source) |
| Is installation on customer machines allowed? | Yes for the runtime files themselves. Whether it's **free** depends on Client vs. Server Application classification (see below). | High that installation is allowed; **Medium-Low on whether it's free** for Spinrise's shape |
| Is deployment on IIS servers allowed? | Technically yes — nothing prohibits it. | High |
| Is deployment on multiple servers (multiple customer sites) allowed? | Yes, but each "Deployment... that is Distributed" may separately require a licensed copy of Crystal Reports per the primary OEM document. | Medium (contested — see contradiction in Risks) |
| Is there a runtime royalty? | Not a per-copy/per-execution royalty found in any source. | Medium-High |
| Is there a per-user fee? | Only if end users need to **edit/refresh** .rpt files themselves (self-service) — one source states each such named user needs their own Crystal Reports licence. Spinrise's users never touch .rpt directly, so this specific trigger likely doesn't apply. | Medium |
| Is there a per-report fee? | No source found suggesting per-report fees. | High |
| Is a server licence required? | **Disputed between sources** — one primary document says yes (per Server-Application deployment); a newer community FAQ implies no, if the third party only consumes PDF output. **Not resolved.** | Low — this is the open risk |
| What requires a paid Crystal Reports Designer licence? | (a) Anyone who needs to **create or edit** .rpt files (not relevant here — Spinrise reuses existing legacy .rpt files, no Designer use planned); (b) possibly, distributing the runtime as part of a "Server Application" to external customers, per the primary OEM document. | (a) High; (b) Medium |

**Recommendation (see §8 for full reasoning): ⚠ Approved with conditions.** Continue internal-server use freely. Do **not** schedule a customer-site (JAT/SCMTS/any future client) deployment until SAP has answered the specific written question in §8 in writing.

---

## 2. Official Evidence

### Evidence Item 1 — SAP OEM Software Use Rights (primary document, retrieved and read in full)

- **Document Title:** *SAP OEM Software Use Rights*
- **Version marking (from document footer, every page):** `SAP OEM Software Use Rights enGLOBAL.v.7-2016`
- **URL (third-party-hosted mirror of the SAP document; I could not locate this on a direct sap.com or help.sap.com URL — see Risks):** https://mhrglobal.com/sites/default/files/2020-07/sap-oem-software-use-rights-english-v7-2016.pdf
- **Relevant sections:** §4.2 "SAP Crystal Reports runtime product" (page 19 of 31)
- **Retrieved:** 22-Jul-2026, full 31-page PDF downloaded and text-extracted for direct quotation (not paraphrased by an intermediate tool)

**Quoted text — Preamble (page 3), governs who this document contractually binds:**

> "The terms set forth in this SAP OEM Software Use Rights document ("Use Terms") apply to any Named Users and Packages (both as defined in Section 1.1.1 hereof) licensed pursuant to the Agreement (including orders placed directly with SAP or through an authorized original equipment manufacturer ("OEM") or other authorized partner of SAP) referencing these Use Terms..."

**Explanation:** This document is explicitly scoped to licensees who hold a formal Agreement/Order Form with SAP or an authorized OEM/partner. **I found no evidence Kalsofte holds such an agreement** — the runtime appears to have been obtained as SAP's free public SDK/redistributable download. Whether this document's specific terms are contractually binding on Kalsofte, versus a simpler click-through EULA bundled with the free download governing instead, is itself unresolved — see Risks §6.

**Quoted text — §4.2.1 Scope (page 19):**

> "This section applies to the runtime product included in SAP Crystal Reports 2008, Crystal Reports XI, SAP Crystal Reports for Visual Studio 2010, and SAP Crystal Reports for Eclipse."

**Explanation:** Does not explicitly name "SAP Crystal Reports, developer version for Microsoft Visual Studio" (the 2011-onward rebrand, version 13.x, which is what Spinrise uses). Community sources describe the 2011+ "developer version" as the direct successor product line to "...for Visual Studio 2010," but this document does not itself confirm that lineage extends its specific terms forward. See Risks §6.

**Quoted text — §4.2.2 Definitions (page 19):**

> "4.2.2.1 'Client Application' means an application developed by Licensee that a) utilizes the Runtime Product, b) is installed fully on an end user's machine, with all report processing local to that machine, and c) adds significant and primary functionality to the Runtime Product."
>
> "4.2.2.2 'Internal Installation' or 'Internally Install' means installing into production Client Applications and/or Server Applications on one or more computers within Licensee's company or organization only in connection with Licensee's internal business purposes."
>
> "4.2.2.3 'Distribution' or 'Distribute' means selling, leasing, licensing or redistributing Client Applications and/or Server Applications to third party end users external to Licensee's company or organization."
>
> "4.2.2.5 'Server Application' means an application developed by Licensee that a) utilizes the Runtime Product, b) allows more than one user to Use the Runtime Product through any middle tier application(s), and c) adds significant and primary functionality to the Runtime Product. A Client Application installed in a Windows terminal server environment (e.g. Citrix or Microsoft Remote Desktop Platform) is a Server Application."

**Explanation:** `CrystalReportService` matches the "Server Application" definition exactly — it is a shared middle-tier service (React → .NET 8 API → CrystalReportService) used by every ERP user, not something installed standalone per end-user machine. It is not a "Client Application."

**Quoted text — §4.2.4 (Internal Installation, page 19):**

> "Licensor grants Licensee a personal, nonexclusive, limited license to Internally Install the Runtime Product with Client Applications and Server Applications."

**Explanation:** This is the clause covering the *current* internal-server-only usage (172.16.16.40). It is free and unrestricted — no purchase, no per-deployment fee — because it stays inside Kalsofte's own organization.

**Quoted text — §4.2.6 (Distribution of Server Applications, page 19) — THE KEY CLAUSE:**

> "Distribution of Server Applications. Subject to Licensee's compliance with all of the terms herein, including without limitation section 4.2.7, Licensor grants Licensee a personal, nonexclusive limited license to Distribute Server Applications to third parties provided that the Licensee has acquired a licensed copy of Crystal Reports for each Deployment of a Server Application that is Distributed, and the version of the Runtime Product utilized by such Server Application is the same version as Licensee's licensed copy of Crystal Reports."

**Explanation:** Under this document's literal terms, deploying `CrystalReportService` at a customer site (JAT, SCMTS, or any future client — all "third parties external to Licensee's company") requires Kalsofte to hold **a licensed copy of Crystal Reports Designer for each such deployment** — i.e., potentially once per customer, not a single flat one-time fee covering unlimited customers. This is the opposite of "no per-report or per-server licence."

**Quoted text — §4.2.7(e) (Runtime Product Distribution Requirements, page 19-20), end-user consent conditions that would also need to flow into any customer contract:**

> "(e) Licensee shall secure the end user's ('End User') consent to terms substantially similar to the following: End User agrees not to modify, disassemble, decompile, translate, adapt or reverse-engineer the Runtime Product or the report file (.RPT) format; End User agrees not to distribute the Runtime Product to any third party or use the Runtime Product on a rental or timesharing basis or to operate a service bureau facility for the benefit of third-parties..."

**Explanation:** Additional condition attached to any Distribution of the runtime, regardless of the licence-per-deployment question — worth including in any future client deployment agreement/terms if this proposal proceeds.

---

### Evidence Item 2 — SAP Crystal Frequently Asked Questions (FAQ), official SAP Community page

- **Document Title:** *SAP Crystal Frequently Asked Questions (FAQ)*
- **URL:** https://pages.community.sap.com/topics/crystal-reports/faq
- **Publication date / version:** Not dated on the page as fetched; content appears actively maintained (references Crystal Reports 2025).
- **Relevant section:** "D. Develop" (per page's own table of contents, confirmed to exist by direct fetch, though the tool used could not render the full anchor-linked table for direct quotation)

**Quoted text (as extracted):**

> "SAP Crystal Report runtime is free for internal use, and as for what version you run, we strongly suggest using the latest version to ensure compatibility."

> "3rd party applications from various vendors can leverage a runtime license of SAP Crystal Reports. These are typically sold with the 3rd party application."

**Explanation:** Confirms free internal use (consistent with Evidence Item 1 §4.2.4). The "3rd party applications... leverage a runtime license... typically sold with the 3rd party application" line is ambiguous on its own — it does not clearly state whether Kalsofte, as the developer embedding the runtime inside Spinrise, needs its own separate licence per customer, or whether this describes a different scenario (an end customer buying a pre-licensed third-party reporting tool). **I could not get a clean, complete verbatim capture of the full "Develop" section's decision-tree** — the fetch tool that first surfaced the "Free (C)/(D), Paid (F)" scenario labels (see Evidence Item 3) could not be made to reproduce the same output on a second, more targeted attempt, and I was blocked from fetching the SAP Community pages directly (HTTP 403) to verify by other means. This is flagged as a genuine gap, not resolved by assumption.

---

### Evidence Item 3 — SAP Crystal Reports for Visual Studio (.NET) page, SAP Community

- **Document Title:** *SAP Crystal Reports for Visual Studio (.NET)*
- **URL:** https://pages.community.sap.com/topics/crystal-reports/visual-studio
- **Relevant section:** Licensing scenarios for runtime distribution (references https://pages.community.sap.com/topics/crystal-reports/faq#d.-1.-sap-crystal-for-developers)

**As extracted by the fetch tool (this is the tool's own summarization of on-page text, not a verbatim quotation I can independently re-verify — see caveat below):**

> "Free (C) For externally deployed desktop applications (including commercial applications)" [when distributing client applications]
>
> "Free (D) If the 3rd party only consumes the files provided by the runtime (i.e. pdf files), or directly inside the application"
>
> "Paid (F) If the 3rd party needs to edit or refresh the .rpt files in self-service then each 3rd party named user must purchase 1x SAP Crystal Reports license"
>
> "It is the responsibility of the application developer to ensure their application is properly licensed before it is redistributed."

**Explanation:** If this scenario matrix is accurately represented, **"Free (D)" appears to describe Spinrise's exact usage pattern** — the ERP exports .rpt to PDF, and the end customer's staff only ever see the resulting PDF; they never touch the .rpt file and never get a report designer. This directly **contradicts** the stricter reading of Evidence Item 1 §4.2.6 (which draws the free/paid line at Client vs. Server Application architecture, not at "does the end user touch the .rpt or just the PDF").

**Caveat — this evidence item is weaker than Item 1:** I attempted twice to independently re-fetch and verify this "Free (C)/(D)/Paid (F)" scenario table verbatim from the underlying FAQ page directly (the presumed source), and could not reproduce the same content on the second attempt — the tool reported it could not locate the labeled scenario table in the FAQ content it was given. I am including this evidence because the fetch tool encountered it once, unprompted, in response to a general query about the Visual Studio download page (not a query I engineered to produce this specific answer) — but I flag it as **secondary evidence that needs direct human confirmation from SAP**, not primary-document-grade proof at the same level as Item 1's directly-quoted PDF text.

---

### Evidence Item 4 — SAP blog: "Announcing Crystal Reports Developer Advantage runtime license"

- **Document Title:** *Announcing Crystal Reports Developer Advantage runtime license*
- **URL:** https://community.sap.com/t5/additional-blog-posts-by-sap/announcing-crystal-reports-developer-advantage-runtime-license/ba-p/12876182
- **Publication date:** Not independently confirmed (the post is widely referenced as a 2011-era announcement; I could not fetch the page directly — blocked, HTTP 403 — so this date is inferred from surrounding community references, not confirmed on the page itself)

**As surfaced via search (paraphrase, not a direct quotation I could verify against the page itself):**

> "Crystal Reports Developer Advantage is a runtime license that provides the license rights to embed the Crystal Reports runtime engine (Java or .Net) in any number of web applications and redistribute it to anyone, for a single fixed price. No royalties or contracts are required, and there is no limit on the number of applications that can be shipped."
>
> "...this applies to any form of redistribution including exposing a web application to external users, where an external user is defined as a non-employee or non-contractor."

**Explanation:** This describes a **specific paid product** (reported single fixed price, historically quoted elsewhere as roughly $2,495 USD / €1,995 one-time) that would resolve the Item 1 §4.2.6 per-deployment requirement with one flat purchase covering unlimited web-app deployments, rather than paying per customer. **I could not confirm this program is still sold in 2026** — I found no 2020s-dated source confirming its current existence, pricing, or whether SAP has folded it into a different current offering. This is a real unknown, not something to assume still applies unchanged from a ~15-year-old announcement.

---

### Evidence Item 5 — Local installation directory (this machine)

- I searched this machine's `C:\Program Files (x86)\SAP BusinessObjects\Crystal Reports for .NET Framework 4.0\` tree (where the 13.0.4000.0 assemblies referenced by T-0193 are installed) for the actual bundled runtime EULA / `RUNTIME.TXT` / license text that a user would have clicked through during the SDK/runtime installer.
- **Result: not found.** Only third-party component licences were present (ICU license, Xerces license) — no SAP-authored Crystal Reports runtime redistribution EULA text exists as a standalone file on this machine's disk.
- **Explanation:** The actual click-through EULA text — which is very likely the document that most directly and currently governs Kalsofte's specific download (as opposed to the formal-OEM-contract-scoped Evidence Item 1), since there is no indication Kalsofte holds a signed SAP OEM Agreement — was not retrievable through this environment. It would need to be captured at the point of installation (a re-run of the installer, or a request to SAP/the download portal for the current EULA text) to close this gap.

---

## 3. Redistribution Rights

| Redistribution scenario | Verdict | Evidence |
|---|---|---|
| Bundled inside an installer | Permitted — no prohibition found in any source. | Item 1 §4.2.5/4.2.6 grant Distribution rights subject to conditions; no source prohibits installer bundling. |
| Installed silently | Not addressed by any source found — no prohibition, no explicit permission either. | Genuine unknown. |
| Redistributed with an application | Permitted, subject to Client vs. Server Application distinction and (for Server Applications) the per-deployment licensed-copy requirement. | Item 1 §4.2.5, §4.2.6 |
| Copied to customer PCs | Free, if the application is a true "Client Application" (installed fully on that PC, all processing local) — this does **not** describe `CrystalReportService`, which is a shared server-side component. | Item 1 §4.2.2.1, §4.2.5 |
| Copied to customer servers | **This is the disputed case.** Item 1 says licensed-copy-per-deployment required (Server Application Distribution). Item 3 (weaker evidence) suggests PDF-only consumption may be free. | Item 1 §4.2.6 vs. Item 3 |
| Installed on IIS | No prohibition found. The licensing question is about Server-vs-Client classification and Distribution, not the specific web server software used. | Item 1 |
| Installed on Windows Server | No prohibition found, same reasoning as above. | Item 1 |

---

## 4. Licensing Restrictions

From Item 1 §4.2.7 and §4.2.8 (quoted above in §2), every restriction found:

- **No reverse engineering:** End users must agree not to "modify, disassemble, decompile, translate, adapt or reverse-engineer the Runtime Product or the report file (.RPT) format."
- **No further redistribution by the end customer:** End users must agree "not to distribute the Runtime Product to any third party or use the Runtime Product on a rental or timesharing basis or to operate a service bureau facility for the benefit of third-parties."
- **No competitive product creation:** End users must agree "not to use the Runtime Product to create for distribution a product that is generally competitive with SAP's product offerings."
- **No format-conversion tooling:** End users must agree not to use the runtime "to create for distribution a product that converts the report file (.RPT) format to an alternative report file format used by any general-purpose report writing, data analysis or report delivery product that is not the property of SAP."
- **Trademark/branding restriction:** Licensee "does not use the name, logo, or trademark of Licensor, or the Software, without prior written permission from SAP."
- **No warranty, no liability (SAP's disclaimer):** §4.2.8 is a standard AS-IS disclaimer — not a restriction on Kalsofte, but worth knowing SAP accepts no liability for defects in the runtime or exported output.
- **Version-matching requirement:** For Server Application Distribution specifically, "the version of the Runtime Product utilized by such Server Application is the same version as Licensee's licensed copy of Crystal Reports" (§4.2.6) — i.e., you can't distribute a newer/older runtime version than the Designer copy you've licensed.
- **Package-bundling restriction:** "Licensee shall not distribute the Runtime Product with any general-purpose report writing, data analysis or report delivery product or any other product that performs the same or similar functions as SAP's product offerings" (§4.2.7(d)) — Spinrise is an ERP, not a competing reporting tool, so this does not appear to restrict the proposed use, but worth having on record.

---

## 5. Commercial Deployment — The Exact Scenario Tested

**Scenario given:** ERP company (Kalsofte) develops Spinrise. Customer (e.g., JAT) purchases the ERP. Installer includes the Crystal Runtime. Customer installs the runtime on their own Windows Server. The ASP.NET application (`CrystalReportService`, via the .NET 8 API) exports existing .rpt reports to PDF. No report designer is installed at the customer site. No Crystal Reports Developer edition is installed on the customer's machines.

**Determination: NOT confirmed compliant without further action. This is precisely the scenario where the two evidence sources disagree (§2, Items 1 vs. 3).**

- Under Item 1 (primary, directly-quoted document): this is a **"Distribution" of a "Server Application"** to a **"third party end user external to Licensee's company"** (the customer, JAT, is external to Kalsofte). §4.2.6 requires Kalsofte to have "acquired a licensed copy of Crystal Reports for each Deployment... that is Distributed" — i.e., potentially Kalsofte must purchase a Crystal Reports Designer licence for **each customer site**, not just once. This directly means the deployment as described is **not automatically compliant** under this document's literal terms.
- Under Item 3 (weaker, unverified secondary evidence): if the customer's staff "only consume the files provided by the runtime (i.e. pdf files)," this is described as a "Free (D)" scenario — which would make the deployment **compliant with no additional purchase**.
- I could not determine which of these governs, or whether both could be simultaneously true depending on some distinction I haven't found (e.g., a possible difference between the 2016 formal-OEM-contract terms and a newer/different click-through EULA for the specific "developer version for Visual Studio" 13.x product line that Kalsofte actually downloaded without a formal SAP contract).

**This is not a case for guessing. See §8 for the exact recommendation.**

---

## 6. Risks — Ambiguities, Contradictions, Unknowns

1. **Direct contradiction between Evidence Item 1 and Evidence Item 3** on whether a Server Application that only exports PDF (no self-service report editing by the end customer) requires a per-deployment Crystal Reports Designer licence. Not resolved by any source found.
2. **Item 1's applicability itself is uncertain.** Its Preamble scopes it to licensees under a formal SAP Agreement/Order Form (direct or via an authorized OEM/partner). I found no evidence Kalsofte has such an agreement — the runtime was apparently obtained as SAP's public free SDK/redistributable download. If no formal Agreement exists, the actual controlling document may be a different, simpler click-through EULA bundled with the installer — which I could not retrieve (see Evidence Item 5; not present on this machine's disk, and I could not access SAP's download portal to trigger a fresh install/EULA display in this environment).
3. **Item 1's stated scope (§4.2.1) names CR 2008/XI/VS2010/Eclipse explicitly, not the 2011+ "developer version for Microsoft Visual Studio" (13.x) product actually in use.** Community sources describe the 13.x "developer version" as the direct successor/rebrand of the CR-for-VS-2010 product line, but I found no document explicitly stating the 2016 OEM terms extend forward to the current 13.x product unchanged. This is an inference, not a confirmed fact.
4. **Evidence Item 4 (the "Developer Advantage" flat-fee runtime licence for unlimited web-app distribution) could not be confirmed as still available/sold in 2026.** If it no longer exists, the "buy one licence to cover unlimited customer deployments" option may not currently exist, leaving only the per-deployment-licence reading of Item 1 §4.2.6 as the applicable paid route.
5. **I was blocked (HTTP 403) from directly fetching several SAP Community Q&A threads** that repeatedly surfaced in search as containing more detailed, dated, possibly SAP-employee-authored answers on this exact question (e.g., `qaq-p/12791407`, `qaq-p/12731300`, `qaq-p/14085008`, `qaq-p/494944`). These may contain more current and more specific guidance than anything I could access. **A human with a browser session (not subject to the same automated-fetch blocking) should read these threads directly** before relying on this document as final.
6. **The SAP Help Portal pages for this exact product (`SAP_CRYSTAL_REPORTS,_DEVELOPER_VERSION_FOR_MICROSOFT_VISUAL_STUDIO`) render as JavaScript single-page applications** that this environment's fetch tool could not extract text from (returned only the page shell/title). These pages may contain the single most authoritative, current, product-specific licensing statement, and remain unread.
7. **No document found gives an exact price** for a per-deployment Crystal Reports Designer licence (if that is indeed the applicable requirement) as of 2026 — only an old (2011-era, unconfirmed-current) $2,495/€1,995 figure for the alternative "Developer Advantage" flat-fee product.

**None of these unknowns should be resolved by assumption. Each is a legitimate open question for SAP directly.**

---

## 7. Final Decision Matrix

| Question | Answer | Evidence |
|---|---|---|
| Runtime free to redistribute? | Yes for Client Applications; **disputed** for Server Applications distributed to external customers | Item 1 §4.2.5 (free) vs. §4.2.6 (conditional) |
| Runtime free for production? | Yes for internal production use (Kalsofte's own servers); **disputed** for customer-site production | Item 1 §4.2.4 vs. §4.2.6 |
| Runtime royalty required? | No per-copy/per-execution royalty found in any source | Items 1–4 (absence of any such clause) |
| Per server fee? | **Disputed** — Item 1 implies a per-deployment Designer licence purchase; Item 3 implies free if PDF-only consumption | Item 1 §4.2.6 vs. Item 3 |
| Per report fee? | No | No source suggests this |
| Customer installation allowed? | Yes, technically — the dispute is about whether it's *free*, not whether it's *allowed* | Item 1 §4.2.6 (allowed, subject to licence) |
| IIS deployment allowed? | Yes, no restriction found | — |
| Windows Server deployment allowed? | Yes, no restriction found | — |
| Existing .rpt export allowed? | Yes — this is exactly what the runtime is designed and licensed to do | Item 1 §4.2.1 scope |
| Report Designer required (at the customer site)? | No — customers never need Crystal Reports Designer installed; that's not in question. What's disputed is whether **Kalsofte** needs to hold a licensed Designer copy per customer deployment. | Item 1 §4.2.6 |

---

## 8. Deployment Recommendation

**⚠ Approved with conditions.**

**What is cleared to continue immediately, no conditions:** All current and further internal-server work (172.16.16.40, any additional internal test/dev servers) — this is unambiguously free "Internal Installation" under every source found, with no dispute. T-0193's proof-of-concept work, further internal testing, further report onboarding onto the internal server, are all fine to continue.

**What is NOT cleared until further action:** Any deployment of `CrystalReportService` to a customer production site (JAT, SCMTS, or any future client server). The evidence is genuinely split between "free if the customer only ever sees PDF output" and "requires Kalsofte to hold a licensed Crystal Reports Designer copy per customer deployment." I am not willing to call this either way on the evidence gathered — that would be guessing on a legal/financial question with real cost exposure, which the CEO's own instruction explicitly warned against ("a licensing gap discovered post-deployment at JAT is not recoverable cleanly").

**Recommended next action — a specific, narrow question to put to SAP directly (not a general "what's your licensing" question, which tends to get a generic answer):**

> "We are deploying SAP Crystal Reports Runtime Engine for .NET, version 13.0.4000.0 (SAP Crystal Reports, developer version for Microsoft Visual Studio), inside a middle-tier ASP.NET Core service that our ERP calls to render existing .rpt files to PDF for end users. End users never see or touch the .rpt file itself, never get a report designer, and only ever receive the rendered PDF. We plan to deploy this service to each of our ERP customers' own Windows servers. Does this require us to hold a separate licensed copy of Crystal Reports Designer for each customer deployment, or is this covered under a PDF-consumption-only exemption? Is the 'Crystal Reports Developer Advantage' runtime licence programme still available, and if so at what current price, and does it cover this scenario?"

Channels to raise this through, in order of likely speed: SAP Support Portal ticket (if Kalsofte has any existing SAP support entitlement), the official SAP Crystal Reports Community FAQ's stated contact for OEM licensing questions (`oem_sales@sap.com`, surfaced in search results as SAP's OEM inquiry address), or a direct SAP account rep if one exists from any other SAP product relationship Kalsofte holds.

**Do not schedule a JAT/SCMTS/client deployment date until a written answer is in hand.** This matches the CEO's own instruction and this document's headline finding — the ambiguity is real, sourced, and not something either of us should resolve by assumption in either direction.

---

## Documents Consulted (full list with URLs)

1. SAP OEM Software Use Rights (enGLOBAL.v.7-2016) — https://mhrglobal.com/sites/default/files/2020-07/sap-oem-software-use-rights-english-v7-2016.pdf *(primary; full text read directly, extensively quoted above)*
2. SAP Crystal Frequently Asked Questions (FAQ) — https://pages.community.sap.com/topics/crystal-reports/faq
3. SAP Crystal Reports for Visual Studio (.NET) — https://pages.community.sap.com/topics/crystal-reports/visual-studio
4. Announcing Crystal Reports Developer Advantage runtime license (SAP blog, date unconfirmed, believed ~2011) — https://community.sap.com/t5/additional-blog-posts-by-sap/announcing-crystal-reports-developer-advantage-runtime-license/ba-p/12876182 *(could not fetch directly — HTTP 403 — content via search-engine summary only)*
5. SAP Crystal Reports Runtime Redistributable Package, SAP Help Portal — https://help.sap.com/docs/r/0d6684e153174710b8b2eb114bb7f843/SP21/en-US/45b2712e6e041014910aba7db0e91070.html *(could not extract — JS-rendered page, only page shell retrieved)*
6. Crystal Reports, developer version for Microsoft Visual Studio, SAP Help Portal — https://help.sap.com/docs/SUPPORT_CONTENT/crystalreports/3354091215.html *(could not extract — same JS-rendering issue)*
7. SAP Crystal Reports for Visual Studio, Visual Studio Marketplace listing (Publisher: SAP SE, version 13.0.27, last updated 23-Jun-2015) — https://marketplace.visualstudio.com/items?itemName=SAPSE.CRforVS
8. SAP Community threads referenced but blocked (HTTP 403) from direct access — recommend a human browser session read these directly:
   - https://community.sap.com/t5/technology-q-a/sap-crystal-reports-runtime-distribution-rights/qaq-p/12791407
   - https://community.sap.com/t5/technology-q-a/crystal-report-runtime-engine-for-net-framework-licensing-requirements/qaq-p/12731300
   - https://community.sap.com/t5/technology-q-a/crystal-report-runtime-license/qaq-p/14085008
   - https://answers.sap.com/questions/394729/sap-crystal-report-runtime-license.html
9. Local machine install directory search (this environment) — `C:\Program Files (x86)\SAP BusinessObjects\Crystal Reports for .NET Framework 4.0\` — searched for bundled EULA/RUNTIME.TXT, none found (only third-party ICU/Xerces licences present)

**Secondary/non-authoritative sources consulted for context only, not cited as evidence above:** cleverence.com summary article; Scribd-hosted document previews (full text inaccessible).
