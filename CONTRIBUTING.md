# CONTRIBUTING.md

## Branch Strategy & Development Workflow
This repository uses a structured branching model to manage ongoing feature development and production bug fixes safely. Direct commits to master and develop are restricted; all changes must go through Pull Requests (PRs).

## Branch Naming Conventions
* `master`: Production-ready code. Only accepts PRs from release preparation or hotfixes.

* `develop`: Main integration branch for the next release. All feature branches branch off and merge back here.

* `feature/*`: Branches created from develop for new features or improvements (e.g., `feature/add-search`).

* `hotfix/*`: Branches created from master for urgent bug fixes on the production version (e.g., `hotfix/fix-critical-bug`).

## Workflow Scenarios
### 1. Feature Development
To work on a new feature or non-urgent task:

1. Create a feature branch from `develop`:

```Bash
git checkout develop
git pull origin develop
git checkout -b feature/your-feature-name
```
2. Implement your changes, commit, and push to the remote repository.

3. Open a Pull Request targeting develop.

### 2. Emergency Production Bug Fixes (Hotfix)
When a bug is found in production (master) that needs immediate patching:

1. Create a hotfix branch from master:

```Bash
git checkout master
git pull origin master
git checkout -b hotfix/your-bug-fix
```

2.Implement the fix and thoroughly test your changes.

3. Submit two Pull Requests to ensure both production and the current development stream receive the fix:

   * PR 1: Target master to release the immediate fix.
   * PR 2: Target develop (using the same hotfix branch or via a backport branch) to ensure the next release includes the fix.

### 3. Release Process
When the features in develop are ready for a new production release:

1. Open a Pull Request from develop targeting master.
2. Once reviewed, merged, and deployed, tag the release on master:

```Bash
git checkout master
git pull origin master
git tag -a vX.Y.Z -m "Release version X.Y.Z"
git push origin vX.Y.Z
```

## Pull Request Rules & Requirements
* Required Reviews: All PRs targeting master or develop require at least one approving review.

* Status Checks: Automated CI checks (test) must pass successfully before a PR can be merged.

* Branch Status: PR branches must be up-to-date with their target branch before merging.