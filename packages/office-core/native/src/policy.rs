//! Total, side-effect-free functions over projections made by the trusted host.
//! No identities, paths, instructions, tool output, credentials or leases cross here.
use serde::{Deserialize, Serialize};

#[derive(Clone, Copy, Debug, Deserialize, Serialize, Eq, PartialEq)]
#[serde(rename_all = "snake_case")]
pub enum Effect {
    NotApplied,
    Applied,
    Unknown,
}

#[derive(Clone, Copy, Debug, Deserialize, Serialize, Eq, PartialEq)]
#[serde(rename_all = "snake_case")]
pub enum Recovery {
    RepeatRead,
    VerifyEffect,
    UserReconcile,
}

#[derive(Clone, Copy, Debug, Deserialize)]
#[serde(rename_all = "snake_case")]
pub enum Capability {
    Read,
    Preview,
    Edit,
    External,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct Observation {
    pub recovery: Recovery,
    pub effect: Option<Effect>,
    pub external_effect: Option<Effect>,
    pub mutated: Option<bool>,
    pub denied: bool,
    pub is_error: bool,
    pub changed: bool,
    pub complete: bool,
}

#[derive(Debug, Deserialize)]
#[serde(rename_all = "camelCase", deny_unknown_fields)]
pub struct QueueState {
    pub session_active: bool,
    pub file_entry: bool,
    pub waiting_file: bool,
    pub running: bool,
    pub session_busy: bool,
}

#[derive(Clone, Copy, Debug, Serialize, Eq, PartialEq)]
#[serde(rename_all = "snake_case")]
pub enum Dispatch {
    WaitSession,
    WaitEditor,
    Defer,
    Claim,
}

#[derive(Debug, Deserialize)]
#[serde(
    tag = "kind",
    content = "input",
    rename_all = "snake_case",
    deny_unknown_fields
)]
pub enum Probe {
    Effect(Observation),
    Schedule(QueueState),
    Recovery(Capability),
}

#[derive(Debug, Serialize, Eq, PartialEq)]
#[serde(tag = "kind", content = "value", rename_all = "snake_case")]
pub enum Decision {
    Effect(Effect),
    Schedule(Dispatch),
    Recovery(Recovery),
}

impl Probe {
    pub fn evaluate(self) -> Decision {
        match self {
            Self::Effect(obs) => Decision::Effect(obs.classify()),
            Self::Schedule(q) => Decision::Schedule(q.dispatch()),
            Self::Recovery(capability) => Decision::Recovery(match capability {
                Capability::Read | Capability::Preview => Recovery::RepeatRead,
                Capability::Edit => Recovery::VerifyEffect,
                Capability::External => Recovery::UserReconcile,
            }),
        }
    }
}

impl QueueState {
    /// A claim decision only permits the host to try an atomic lease acquisition.
    pub fn dispatch(&self) -> Dispatch {
        if !self.session_active {
            return Dispatch::WaitSession;
        }
        if self.file_entry {
            return if self.waiting_file {
                Dispatch::Defer
            } else {
                Dispatch::WaitEditor
            };
        }
        if self.running || self.session_busy {
            Dispatch::Defer
        } else {
            Dispatch::Claim
        }
    }
}

impl Observation {
    /// Mirrors taskToolEffect. An acknowledgement of a mutation does not
    /// establish a saved version, permission to retry or completed delivery.
    pub fn classify(&self) -> Effect {
        use Effect::*;
        use Recovery::*;
        if self.denied || self.recovery == RepeatRead {
            return NotApplied;
        }
        let explicit = [self.effect, self.external_effect];
        for result in [Unknown, Applied, NotApplied] {
            if explicit.contains(&Some(result)) {
                return result;
            }
        }
        let modified = self.mutated.unwrap_or(false);
        if self.complete && self.changed {
            return Applied;
        }
        match self.recovery {
            VerifyEffect if modified && !self.is_error => Applied,
            VerifyEffect if self.complete && !modified => NotApplied,
            UserReconcile if !self.is_error => {
                if modified {
                    Applied
                } else {
                    NotApplied
                }
            }
            _ => Unknown,
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    fn write() -> Observation {
        Observation {
            recovery: Recovery::VerifyEffect,
            effect: None,
            external_effect: None,
            mutated: None,
            denied: false,
            is_error: true,
            changed: false,
            complete: false,
        }
    }

    #[test]
    fn evidence_priority_prevents_unintended_replay() {
        let mut obs = write();
        assert_eq!(obs.classify(), Effect::Unknown);
        obs.mutated = Some(true);
        obs.is_error = false;
        assert_eq!(obs.classify(), Effect::Applied);
        obs.effect = Some(Effect::NotApplied);
        assert_eq!(obs.classify(), Effect::NotApplied);
        obs.external_effect = Some(Effect::Applied);
        assert_eq!(obs.classify(), Effect::Applied);
        obs.effect = Some(Effect::Unknown);
        assert_eq!(obs.classify(), Effect::Unknown);
        obs.denied = true;
        assert_eq!(obs.classify(), Effect::NotApplied);
    }

    #[test]
    fn read_only_and_recoverable_results_are_distinct() {
        let mut obs = write();
        obs.complete = true;
        assert_eq!(obs.classify(), Effect::NotApplied);
        obs.changed = true;
        assert_eq!(obs.classify(), Effect::Applied);
        obs.recovery = Recovery::RepeatRead;
        assert_eq!(obs.classify(), Effect::NotApplied);
        obs.recovery = Recovery::UserReconcile;
        obs.complete = false;
        assert_eq!(obs.classify(), Effect::Unknown);
    }

    #[test]
    fn a_file_is_never_dispatched_like_a_workspace_task() {
        let mut q = QueueState {
            session_active: false,
            file_entry: true,
            waiting_file: false,
            running: false,
            session_busy: false,
        };
        assert_eq!(q.dispatch(), Dispatch::WaitSession);
        q.session_active = true;
        assert_eq!(q.dispatch(), Dispatch::WaitEditor);
        q.waiting_file = true;
        assert_eq!(q.dispatch(), Dispatch::Defer);
        q.file_entry = false;
        assert_eq!(q.dispatch(), Dispatch::Claim);
        q.session_busy = true;
        assert_eq!(q.dispatch(), Dispatch::Defer);
    }
}
