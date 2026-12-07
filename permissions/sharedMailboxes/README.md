> [!IMPORTANT]
> The legacy shared mailbox permissions (one entitlement per shared mailbox, with the access rights set in the script) have been removed from this connector.
> The last version of the legacy scripts is available in release v3.5.0: [permissions/sharedMailboxes (v3.5.0)](https://github.com/Tools4everBV/HelloID-Conn-Prov-Target-ExchangeOnline/tree/v3.5.0/permissions/sharedMailboxes).

> [!WARNING]
> These shared mailbox permissions are not backwards compatible with the legacy shared mailbox permissions.
> The permission scripts generate separate entitlements for Full Access, Send As and Send on Behalf.
> Do not replace the scripts of an existing legacy permissions tile. Add a new permissions tile and select the appropriate entitlements in the business rules.
