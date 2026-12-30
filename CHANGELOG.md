# Changelog

Versions are numbered as major.minor.patch: a fix raises the last number, something new the middle one, and a change that needs work from whoever runs or uses the connector the first.

For a release, change the number in `package.json`, `package-lock.json` and `src/config.ts`, and add it here at the top. A test checks that the four agree.

## 1.1.0 (2026-12-30)

- Where Claude cannot show the approval card, such as in a project, an invite can now have a Teams link, repeats, optional people, rooms and the private mark too. The approval page shows all of them.
- After the press, that page says so if Microsoft does not show the Teams link or the private mark.

## 1.0.0 (2026-12-30)

The first numbered release. It holds everything built before it, and:

- Calendar events can be marked as private, and the mark can be taken off again: when an invite is created, when a meeting is changed and when an own entry is saved. For invites and meetings the approval card shows it.
- After marking an event, the connector checks Microsoft's answer and says so if the mark is not there.
- The container image has the version in its tag.
