# StoragePolicyManager test plan

How to test `Invoke-StoragePolicyManager.ps1` in a lab: which lab, which
test set, which cases, and what came out. Labs are named by code only;
addresses live outside this repository.

## Labs

| Code | What | Role in the tests |
|---|---|---|
| **L8** | vCenter 8.0 U3, no hosts | Export source for vSphere 8 |
| **LA** | VCF 9.1.1 management vCenter (vSAN) | Main target; scale tests |
| **LB** | VCF 9.0.2 management vCenter | Second source/target |

## Test sets

| Script | What it builds | Cleanup |
|---|---|---|
| `New-SPMTestSet.ps1` | Functional set: tag category `SPM-T-Tier` (Gold, Silver, Bronze) and five policies (one tag rule, Gold OR Silver, vSAN FTT 1, vSAN FTT 1 + stripe 2 + force provisioning, a policy on the Bronze tag). `-Mode Tags` on the target creates Gold and Silver only | `-Mode Remove` |
| `New-SPMScaleSet.ps1` | Scale set: tag category `SPM-S-Tier` with 20 tags and `-PolicyCount` policies (default 150): tag rules (one to three rule sets), vSAN rules (FTT 0-2, stripe 1-4, object space reservation, force provisioning), and a vSAN + tag rule in one rule set. `-Mode Tags` creates the tags only | `-Mode Remove` |

## Test cases

### A. Functional (New-SPMTestSet.ps1)

| # | Lab | Steps | Expected | Result |
|---|---|---|---|---|
| F1 | L8 to LA | Create on L8, Tags on LA, Export each policy, Import on LA, Show on both, Remove on both | Four of five policies with the same rule sets; Bronze reports the missing tag | 2026-11-16: four of five **pass**; Bronze fails with SPBM's *"cannot have both CommonRule and AnyOfRuleSets null or empty"* (#6; fixed in 1.5.1, see R1-R4 below; F1 itself not rerun) |

### B. Scale (New-SPMScaleSet.ps1)

| # | Steps | Expected | Result (LA, 2026-11-19, 1.3.0) |
|---|---|---|---|
| S1 | Create 150 policies | 50 tag, 50 vSAN, 50 mixed | **pass**, 37 s |
| S2 | Export `-PolicyName 'SPM-S-*' -FilePath <folder>` | 150 files | **pass**, 4 s |
| S3 | Remove, then `-Mode Tags`, then Import the 150 files | 150 created, 0 failed; a line per policy in the console | **pass**, about 80 s (0.5 s per policy) |
| S4 | Export again, compare with S2 (without the export time) | 0 differences | **pass** |
| S5 | Remove | Policies and tag category gone | **pass** |

**1.4.0 (W38, #9), 2026-11-27, lab B (vCenter 9.0.2, certificate not trusted by the laptop):** start without `-vCenterServer`, certificate question, error trap. `-Mode Export -FilePath <folder>` (without `-FilePath` a folder prompt comes first); answers from stdin; read-only.

| # | Steps | Result |
|---|---|---|
| W1 | No `-vCenterServer`; `1` at the vCenter list, `y` at the certificate question, `q` at the policy picker | **pass**: list `[1] vc-mgmt-a.site-a.vcf.two`, `[2] vc-mgmt-a.site-a.vcf.lab`, `[3] 192.168.2.65`; WARNING "The certificate of ... is not trusted ..."; "Certificate check off for this run"; connected (9.0.2); "Cancelled.", exit 0 |
| W2 | Same, `n` | **pass**: ERROR "Failed to connect ...: Error: Invalid server certificate ...", exit 1 |
| W3 | `-vCenterServer` given, stdin closed | **pass**: "No console input available ... Continue without checking the certificate for this run? (y/N)", exit 2 |
| W4 | `-SkipCertificateValidation`, `q` at the picker | **pass**: no question, connected, exit 0 |
| W5 | `q` at the vCenter prompt | **pass**: "Cancelled.", exit 0 |
| W6 | No `-vCenterServer`, stdin closed | **pass**: "No console input ... The script asked: vCenter", exit 2 |

The home vCenter (.65) was off during a first run: picking it gave "Failed to connect ... (192.168.2.65:443)", exit 1. Not provoked: the error trap.

**1.5.0 (-DryRun, #16, W30), 2026-11-27, lab B (vCenter 9.0.2):** an export of the 18 storage policies of lab B (read-only), then dry-run imports into lab B itself.

| # | Steps | Result |
|---|---|---|
| D1 | `vSAN Stretched ESA Default Policy - RAID6` with `-NewPolicyName SPM-DryRun-Test -DryRun` | **pass**: "DRY RUN: nothing will be changed", "[DryRun] Would create 'SPM-DryRun-Test' with 1 rule set(s).", "Dry run complete: 1 policy(s) would be created ...", "Dry run: nothing was changed.", exit 0 |
| D2 | Same file, own name, `-DryRun` | **pass**: "already exists: skipped", exit 0 |
| D3 | All 18 files, `-DryRun` | **pass**: "0 policy(s) would be created ..., 18 skipped (already exists)", exit 0 |
| D4 | `-Mode Export -DryRun` | **pass**: "[WARN] -DryRun only applies in Import mode and will be ignored." |
| D5 | Check afterwards | **pass**: "No policy matches 'SPM-DryRun-Test'" |

Not covered then: a dry run with rule parts left out; covered by R2 and R3 below (1.5.1).

**1.5.1 (#6), 2026-12-04, lab B (vCenter 9.0.2):** read-only. Export of one policy, then two hand-made files: `SPM-T-NoRule` (one rule set, only a tag `SPM-T-Missing/Nope` that doesn't exist) and `SPM-T-Mixed` (that rule set plus the real rule set of the exported policy).

| # | Steps | Result |
|---|---|---|
| E1 | Export `-PolicyName 'vSAN Stretched ESA Default Policy - RAID6' -FilePath <folder>\one.json` | **pass**: "Exported ... to: <folder>\one.json", exit 0 |
| E2 | Export `-PolicyName 'vSAN*' -FilePath <folder>\many.json` (6 match) | **pass**: ERROR "-FilePath names one file (...), but 6 policies are selected. Give a folder instead, or export one policy.", exit 1, no file |
| E3 | Export `-FilePath <folder>\x.txt` | **pass**: ERROR "-FilePath for Export is a folder, or one .json file for a single policy", exit 1 |
| R1 | Import `SPM-T-NoRule` (real run) | **pass**: tag not found, "Rule set 1 of 1: no rule left ..., rule set dropped", "'SPM-T-NoRule' not created: no rule is left ...", summary "1 not created (no rule left), 0 failed" (yellow), exit 0 |
| R2 | Same with `-DryRun` | **pass**: "[DryRun] 'SPM-T-NoRule' would not be created ...", "1 would not be created (no rule left)", exit 0 |
| R3 | Import `SPM-T-Mixed` with `-DryRun` | **pass**: "Rule set 1 of 2: no rule left ..., rule set dropped", "[DryRun] Would create 'SPM-T-Mixed' with 1 rule set(s), 2 rule part(s) left out", exit 0 |
| R4 | Check afterwards: Export `-PolicyName 'SPM-T-*'` | **pass**: "No policy matches", nothing created on lab B |

## Open points

- Import into a second vCenter at scale (LA to LB) not yet run: needs a
  saved credential for LB.
- Scale not run on L8 (vCenter 8, no vSAN capabilities without hosts).
