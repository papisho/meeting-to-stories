---
name: servicenow-story-writer
description: Write or check agile stories for ServiceNow development so they are clear, testable and specific enough for a developer or an AI coding agent to build from. Use when drafting a new story, rewriting an existing one, or reviewing stories before they go into the rm_story table.
---

# ServiceNow story writer

Use this skill to write or review agile stories for ServiceNow work. It has two parts:

- **The rules below.** Follow them when writing a story.
- **`scripts/check_story.py`**, a deterministic checker. Run it on every story you write
  and fix anything it flags before handing the story to a person.

```
python scripts/check_story.py story.json      # one story as JSON: short_description, description, acceptance_criteria (list)
```

It prints a JSON list of warnings. An empty list means the story passed.

## Story rules

1. **Description format.** "As a <role>, I want <capability>, so that <benefit>." Use a real
   role (hiring manager, HR onboarding coordinator), never "user" on its own.
2. **Short description.** Under 100 characters, starts with a verb or names the feature,
   no period at the end. It's the line people scan in a list.
3. **Acceptance criteria.** Between 2 and 7, each one a single testable statement. Someone
   should be able to read it and say pass or fail. Prefer "Given / When / Then" or a plain
   "When X, Y happens" sentence. Each one names who or what acts (a role, a flow, a task
   for a named group) and the result you can see. Keep the meeting's exact units: "3
   business days", never just "3 days".
4. **No vague words** in acceptance criteria: easy, user-friendly, fast, quickly, intuitive,
   seamless, robust, appropriate, properly, accessible, handled, as needed, etc. Replace them with a number or a
   concrete behavior ("loads in under 2 seconds", "shows an error under the field").
5. **Be specific to ServiceNow.** Name the thing being built: catalog item, variable, user
   criteria, role, ACL, Flow Designer flow, notification, SLA definition, report, dashboard,
   or table (sc_req_item, sc_task, sys_user). Stories get handed to developers and to AI
   coding agents, so "the system should handle it" isn't enough.
6. **Configure before you customize.** Prefer out-of-box features (user criteria, Flow
   Designer, UI policies, notifications) over custom scripts. Never ask to modify
   out-of-box tables or baseline code.
7. **Only what was agreed.** Every detail in a story has to trace back to the source
   (meeting quote, existing story, or a person's answer). If something is unclear, write an
   open question instead of guessing, and keep the guess out of the story.
9. **One change, one story.** If the meeting comes back to the same topic twice, that's
   still one story. Merge the details instead of writing a second story.
8. **When updating a story,** change only what the new information changes and keep the
   rest of the wording. Reviewers compare before and after line by line.
