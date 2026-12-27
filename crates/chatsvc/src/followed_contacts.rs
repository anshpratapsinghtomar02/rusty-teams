use std::collections::HashSet;

use serde::{Deserialize, Serialize};
use serde_json::{Map, Value, json};
use session::{Method, Request, Session};

use crate::cards::{CardTransport, DEFAULT_MT_REGION, SessionCardTransport, spaces_scope};
use crate::error::{Error, Result};
use crate::messages::encode;

pub const MAX_FOLLOWED_CONTACTS: usize = 15;
const TAGGED_DISPLAY_NAME: &str = "Tagged";
const MAX_PAGES: usize = 20;

#[derive(Debug, Clone, PartialEq, Eq, Serialize, Deserialize)]
pub struct FollowedContact {
    pub user_id: String,
    pub name: String,
}

#[derive(Debug, Clone, PartialEq, Eq)]
struct ContactRecord {
    id: String,
    user_id: Option<String>,
    name: String,
    mri: Option<String>,
    default_email: Option<String>,
    system_tags: Vec<Value>,
}

impl ContactRecord {
    fn is_followed(&self) -> bool {
        self.system_tags.iter().any(|tag| {
            tag.get("displayName").and_then(Value::as_str) == Some(TAGGED_DISPLAY_NAME)
                && tag.get("action").and_then(Value::as_str) != Some("Delete")
        })
    }
}

pub struct FollowedContactsClient<T: CardTransport = SessionCardTransport> {
    transport: T,
    mt_base: String,
}

impl FollowedContactsClient<SessionCardTransport> {
    pub fn new(session: &Session) -> Self {
        Self::with_transport(SessionCardTransport::new(session), DEFAULT_MT_REGION)
    }
}

impl<T: CardTransport> FollowedContactsClient<T> {
    pub fn with_transport(transport: T, mt_region: &str) -> Self {
        Self {
            transport,
            mt_base: format!("https://teams.cloud.microsoft/api/mt/{mt_region}/beta"),
        }
    }

    pub fn list_url(&self, skip_token: Option<&str>) -> String {
        match skip_token.filter(|token| !token.is_empty()) {
            Some(token) => format!(
                "{}/contactsv3/?pageSize=1000&skipToken={}",
                self.mt_base,
                encode(token)
            ),
            None => format!("{}/contactsv3/?pageSize=1000", self.mt_base),
        }
    }

    pub fn patch_url(&self, contact_id: &str) -> String {
        format!(
            "{}/contactsv3/{}?isConcatenatedId=false",
            self.mt_base,
            encode(contact_id)
        )
    }

    pub fn create_url(&self) -> String {
        format!("{}/contactsv3/", self.mt_base)
    }

    pub async fn read_followed(&self) -> Result<Vec<FollowedContact>> {
        let contacts = self.list_contacts().await?;
        Ok(contacts
            .into_iter()
            .filter(ContactRecord::is_followed)
            .filter_map(|contact| {
                let user_id = contact.user_id?;
                Some(FollowedContact {
                    user_id,
                    name: contact.name,
                })
            })
            .collect())
    }

    pub async fn set_followed(&self, tenant_id: &str, user_id: &str, follow: bool) -> Result<()> {
        let clean_user = normalize_user_id(user_id);
        if clean_user.is_empty() {
            return Err(Error::UnexpectedAnswer(
                "followed contact requires a user id".into(),
            ));
        }

        let contacts = self.list_contacts().await?;
        let followed_count = contacts.iter().filter(|c| c.is_followed()).count();
        let existing = contacts
            .into_iter()
            .find(|c| c.user_id.as_deref() == Some(clean_user));

        if follow {
            if existing.as_ref().is_some_and(ContactRecord::is_followed) {
                return Ok(());
            }
            if followed_count >= MAX_FOLLOWED_CONTACTS {
                return Err(Error::UnexpectedAnswer(format!(
                    "cannot follow more than {MAX_FOLLOWED_CONTACTS} contacts"
                )));
            }
            if let Some(contact) = existing {
                self.patch_tagged(&contact, "Post").await
            } else {
                self.create_tagged(tenant_id, clean_user).await
            }
        } else {
            let Some(contact) = existing else {
                return Ok(());
            };
            if !contact.is_followed() {
                return Ok(());
            }
            self.patch_tagged(&contact, "Delete").await
        }
    }

    async fn list_contacts(&self) -> Result<Vec<ContactRecord>> {
        let mut all = Vec::new();
        let mut skip_token: Option<String> = None;
        let mut seen_tokens = HashSet::new();

        for _ in 0..MAX_PAGES {
            let url = self.list_url(skip_token.as_deref());
            let answer = self
                .transport
                .send(Request::get(url), spaces_scope())
                .await?;
            if !answer.is_success() {
                return Err(Error::Session(session::Error::api(
                    answer.status,
                    "contactsv3",
                    answer.body,
                )));
            }
            all.extend(parse_contacts(&answer.body));
            let next = next_skip_token(&answer.body);
            match next {
                Some(token) if seen_tokens.insert(token.clone()) => {
                    skip_token = Some(token);
                }
                _ => break,
            }
        }

        Ok(all)
    }

    async fn patch_tagged(&self, contact: &ContactRecord, action: &str) -> Result<()> {
        let mut tags: Vec<Value> = contact
            .system_tags
            .iter()
            .filter(|tag| {
                tag.get("displayName").and_then(Value::as_str) != Some(TAGGED_DISPLAY_NAME)
            })
            .cloned()
            .collect();
        tags.push(json!({
            "displayName": TAGGED_DISPLAY_NAME,
            "action": action,
        }));

        let mut body = Map::new();
        body.insert("id".to_owned(), Value::String(contact.id.clone()));
        if let Some(mri) = &contact.mri {
            body.insert("mri".to_owned(), Value::String(mri.clone()));
        }
        if let Some(email) = &contact.default_email {
            body.insert("defaultEmail".to_owned(), Value::String(email.clone()));
        }
        body.insert("systemTags".to_owned(), Value::Array(tags));

        let url = self.patch_url(&contact.id);
        let request = Request::with_body(Method::Patch, url, Value::Object(body));
        let answer = self.transport.send(request, spaces_scope()).await?;
        if !answer.is_success() {
            return Err(Error::Session(session::Error::api(
                answer.status,
                "contactsv3.patch",
                answer.body,
            )));
        }
        Ok(())
    }

    async fn create_tagged(&self, tenant_id: &str, clean_user: &str) -> Result<()> {
        let tenant_id = tenant_id.trim();
        if tenant_id.is_empty() {
            return Err(Error::UnexpectedAnswer(
                "creating a followed contact requires a tenant id".into(),
            ));
        }
        let body = json!({
            "webAccounts": [{
                "userId": format!("OID:{clean_user}@{tenant_id}"),
                "service": { "name": "Profile" },
                "source": { "type": "Profile" },
            }],
            "systemTags": [{
                "displayName": TAGGED_DISPLAY_NAME,
            }],
        });
        let request = Request::with_body(Method::Post, self.create_url(), body);
        let answer = self.transport.send(request, spaces_scope()).await?;
        if !answer.is_success() {
            return Err(Error::Session(session::Error::api(
                answer.status,
                "contactsv3.create",
                answer.body,
            )));
        }
        Ok(())
    }
}

fn normalize_user_id(raw: &str) -> &str {
    let trimmed = raw.trim();
    let without_orgid = trimmed.strip_prefix("8:orgid:").unwrap_or(trimmed);
    let without_oid = without_orgid.strip_prefix("OID:").unwrap_or(without_orgid);
    without_oid.split('@').next().unwrap_or(without_oid).trim()
}

fn next_skip_token(body: &Value) -> Option<String> {
    body.get("skipToken")
        .or_else(|| body.get("nextSkipToken"))
        .and_then(Value::as_str)
        .map(str::trim)
        .filter(|s| !s.is_empty())
        .map(str::to_owned)
}

fn parse_contacts(body: &Value) -> Vec<ContactRecord> {
    let Some(items) = body
        .get("contacts")
        .or_else(|| body.get("value"))
        .and_then(Value::as_array)
    else {
        return Vec::new();
    };
    items
        .iter()
        .filter_map(|item| {
            let id = item.get("id").and_then(Value::as_str)?.to_owned();
            let mri = item.get("mri").and_then(Value::as_str).map(str::to_owned);
            let default_email = item
                .get("defaultEmail")
                .and_then(Value::as_str)
                .map(str::to_owned);
            let web_user = item
                .get("webAccounts")
                .and_then(Value::as_array)
                .and_then(|accounts| {
                    accounts
                        .iter()
                        .filter_map(|acc| acc.get("userId").and_then(Value::as_str))
                        .next()
                });
            let user_id = mri
                .as_deref()
                .or(web_user)
                .map(normalize_user_id)
                .filter(|s| !s.is_empty())
                .map(str::to_owned);
            let name = item
                .get("displayName")
                .and_then(Value::as_str)
                .map(str::trim)
                .filter(|s| !s.is_empty())
                .map(str::to_owned)
                .or_else(|| default_email.clone())
                .or_else(|| user_id.clone())
                .unwrap_or_else(|| id.clone());
            let system_tags = item
                .get("systemTags")
                .and_then(Value::as_array)
                .cloned()
                .unwrap_or_default();
            Some(ContactRecord {
                id,
                user_id,
                name,
                mri,
                default_email,
                system_tags,
            })
        })
        .collect()
}

#[cfg(test)]
mod tests {
    use std::collections::VecDeque;
    use std::sync::Mutex;

    use session::{ApiResponse, Scope};

    use super::*;

    struct MockTransport {
        responses: Mutex<VecDeque<ApiResponse>>,
        requests: Mutex<Vec<Request>>,
    }

    impl MockTransport {
        fn new(responses: Vec<ApiResponse>) -> Self {
            Self {
                responses: Mutex::new(responses.into()),
                requests: Mutex::new(Vec::new()),
            }
        }

        fn take_requests(&self) -> Vec<Request> {
            std::mem::take(&mut *self.requests.lock().unwrap())
        }
    }

    impl CardTransport for MockTransport {
        async fn send(&self, request: Request, _scope: Scope) -> Result<ApiResponse> {
            self.requests.lock().unwrap().push(request);
            Ok(self.responses.lock().unwrap().pop_front().unwrap())
        }
    }

    #[tokio::test]
    async fn read_followed_filters_tagged_contacts_and_paginates() {
        let page1 = json!({
            "contacts": [
                {
                    "id": "c1",
                    "mri": "8:orgid:u1",
                    "displayName": "Anna",
                    "systemTags": [{ "displayName": "Tagged" }]
                },
                {
                    "id": "c2",
                    "mri": "8:orgid:u2",
                    "displayName": "Bob",
                    "systemTags": []
                }
            ],
            "skipToken": "next-page"
        });
        let page2 = json!({
            "contacts": [
                {
                    "id": "c3",
                    "webAccounts": [{ "userId": "OID:u3@tenant-1" }],
                    "defaultEmail": "clara@example.com",
                    "systemTags": [{ "displayName": "Tagged" }]
                }
            ]
        });
        let transport = MockTransport::new(vec![
            ApiResponse {
                status: 200,
                body: page1,
                retry_after: None,
            },
            ApiResponse {
                status: 200,
                body: page2,
                retry_after: None,
            },
        ]);
        let client = FollowedContactsClient::with_transport(transport, "emea");

        let followed = client.read_followed().await.unwrap();
        assert_eq!(
            followed,
            vec![
                FollowedContact {
                    user_id: "u1".into(),
                    name: "Anna".into()
                },
                FollowedContact {
                    user_id: "u3".into(),
                    name: "clara@example.com".into()
                },
            ]
        );
        let reqs = client.transport.take_requests();
        assert_eq!(
            reqs[0].url,
            "https://teams.cloud.microsoft/api/mt/emea/beta/contactsv3/?pageSize=1000"
        );
        assert_eq!(
            reqs[1].url,
            "https://teams.cloud.microsoft/api/mt/emea/beta/contactsv3/?pageSize=1000&skipToken=next-page"
        );
    }

    #[tokio::test]
    async fn follow_existing_contact_patches_tagged_and_unfollow_deletes() {
        let contacts = json!({
            "contacts": [{
                "id": "c1",
                "mri": "8:orgid:u1",
                "defaultEmail": "anna@example.com",
                "displayName": "Anna",
                "systemTags": [{ "displayName": "OtherTag" }]
            }]
        });
        let contacts_tagged = json!({
            "contacts": [{
                "id": "c1",
                "mri": "8:orgid:u1",
                "defaultEmail": "anna@example.com",
                "displayName": "Anna",
                "systemTags": [{ "displayName": "OtherTag" }, { "displayName": "Tagged" }]
            }]
        });
        let transport = MockTransport::new(vec![
            ApiResponse {
                status: 200,
                body: contacts,
                retry_after: None,
            },
            ApiResponse {
                status: 200,
                body: json!({}),
                retry_after: None,
            },
            ApiResponse {
                status: 200,
                body: contacts_tagged,
                retry_after: None,
            },
            ApiResponse {
                status: 200,
                body: json!({}),
                retry_after: None,
            },
        ]);
        let client = FollowedContactsClient::with_transport(transport, "emea");

        client.set_followed("t1", "u1", true).await.unwrap();
        client
            .set_followed("t1", "8:orgid:u1", false)
            .await
            .unwrap();

        let reqs = client.transport.take_requests();
        assert_eq!(reqs[1].method, Method::Patch);
        assert_eq!(
            reqs[1].url,
            "https://teams.cloud.microsoft/api/mt/emea/beta/contactsv3/c1?isConcatenatedId=false"
        );
        assert_eq!(
            reqs[1].body.as_ref().unwrap()["systemTags"],
            json!([
                { "displayName": "OtherTag" },
                { "displayName": "Tagged", "action": "Post" }
            ])
        );
        assert_eq!(reqs[3].method, Method::Patch);
        assert_eq!(
            reqs[3].body.as_ref().unwrap()["systemTags"],
            json!([
                { "displayName": "OtherTag" },
                { "displayName": "Tagged", "action": "Delete" }
            ])
        );
    }

    #[tokio::test]
    async fn follow_missing_contact_creates_contact_with_tagged() {
        let transport = MockTransport::new(vec![
            ApiResponse {
                status: 200,
                body: json!({ "contacts": [] }),
                retry_after: None,
            },
            ApiResponse {
                status: 201,
                body: json!({ "id": "new-1" }),
                retry_after: None,
            },
        ]);
        let client = FollowedContactsClient::with_transport(transport, "emea");

        client
            .set_followed("tenant-1", "user-9", true)
            .await
            .unwrap();

        let reqs = client.transport.take_requests();
        assert_eq!(reqs[1].method, Method::Post);
        assert_eq!(
            reqs[1].url,
            "https://teams.cloud.microsoft/api/mt/emea/beta/contactsv3/"
        );
        assert_eq!(
            reqs[1].body.as_ref().unwrap(),
            &json!({
                "webAccounts": [{
                    "userId": "OID:user-9@tenant-1",
                    "service": { "name": "Profile" },
                    "source": { "type": "Profile" }
                }],
                "systemTags": [{ "displayName": "Tagged" }]
            })
        );
    }

    #[tokio::test]
    async fn follow_enforces_max_15_limit() {
        let existing: Vec<Value> = (0..15)
            .map(|i| {
                json!({
                    "id": format!("c{i}"),
                    "mri": format!("8:orgid:u{i}"),
                    "displayName": format!("User {i}"),
                    "systemTags": [{ "displayName": "Tagged" }]
                })
            })
            .collect();
        let transport = MockTransport::new(vec![ApiResponse {
            status: 200,
            body: json!({ "contacts": existing }),
            retry_after: None,
        }]);
        let client = FollowedContactsClient::with_transport(transport, "emea");

        let err = client
            .set_followed("tenant-1", "u16", true)
            .await
            .unwrap_err();
        assert!(err.to_string().contains("15"));
    }
}
