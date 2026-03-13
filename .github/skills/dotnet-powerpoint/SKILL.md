---
name: dotnet-powerpoint
description: 'Implement and validate .NET PowerPoint features using Open XML in SIUTeam.PPT. Use for API additions, demo integration, regression tests, golden snapshots, and roadmap updates.'
argument-hint: 'Describe the feature or priority to implement, for example: add template placeholders with tests'
user-invocable: true
---

# Dotnet PowerPoint Workflow

## Outcome
Deliver a production-ready PowerPoint feature in SIUTeam.PPT with:
- Library API implemented in SIUTeam.PPT
- Example usage added in SIUTeam.PPT.Example
- Automated tests added in SIUTeam.PPT.Tests
- Package validity and snapshot stability verified
- Roadmap or plan status updated

## When To Use
Use this skill when requests include keywords like:
- dotnet powerpoint
- openxml pptx feature
- add slide/chart/theme/layout/background api
- update example deck
- add or fix golden file tests
- finish roadmap priority

## Procedure
1. Define scope and acceptance criteria.
- Convert the request into a clear deliverable list: API surface, demo behavior, tests, and validation checks.
- Identify touched layers: document-level API, slide-level API, models/enums, tests, and plan tracking.

2. Implement API in the core library.
- Add or update models in SIUTeam.PPT for options and enums.
- Implement fluent API methods in document and slide classes.
- Preserve existing public API style and chaining patterns.

Decision points:
- If behavior is document-wide, implement on PptxDocument.
- If behavior targets one slide, implement on PptxSlide.
- If Open XML enum coverage is incomplete, map custom enums to the closest valid SDK enum.

3. Integrate into the example project.
- Demonstrate the new API in DemoDeckBuilder with realistic content.
- Prefer showcasing both common and advanced usage.
- Keep example output valid for PowerPoint open/save roundtrips.

4. Add and harden tests.
- Add focused tests for new behavior in SIUTeam.PPT.Tests.
- Validate package correctness with OpenXmlValidator.
- Add golden snapshot assertions for stable XML-based regression checks.

Decision points:
- If generated IDs are non-deterministic (relationship IDs, axis IDs), normalize them before snapshot comparison.
- If tests depend on sample assets, ensure those assets are copied to output in project settings.

5. Run verification loop.
- Build and run tests until green.
- Generate the example deck and validate no package errors.
- Re-run tests after any normalization or mapping changes.

Recommended commands:
- dotnet test .\SIUTeam.PPT.Tests\SIUTeam.PPT.Tests.csproj
- dotnet run --project .\SIUTeam.PPT.Example\SIUTeam.PPT.Example.csproj

6. Update execution tracking.
- Mark completed roadmap items in plan.md.
- Keep completion status explicit and current.

## Quality Gates
A task is complete only when all checks pass:
- API compiles and remains fluent.
- Tests pass for the full test project.
- OpenXmlValidator reports zero errors for produced files.
- Golden snapshots are stable after normalization of non-semantic IDs.
- Example project exercises the new API path.
- Relevant plan checklist is updated.

## Completion Checklist
- [ ] Core API implemented
- [ ] Example updated
- [ ] Tests added or updated
- [ ] Validation clean
- [ ] Golden snapshots stable
- [ ] plan.md updated
