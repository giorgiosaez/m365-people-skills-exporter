# Run the People Skills Export from Copilot Studio

This guide creates a Copilot Studio tool that runs when a user asks the agent to export Microsoft 365 People Skills.

## Architecture

```mermaid
flowchart LR
    User[User asks Copilot] --> Agent[Copilot Studio agent]
    Agent --> Flow[Agent flow]
    Flow --> Graph[Microsoft Graph]
    Flow --> Storage[SharePoint or OneDrive]
    Storage --> Link[CSV file link]
    Flow --> Agent
```

The flow uses a delegated Microsoft Graph connection owned by the flow maker. The person chatting with the agent does not automatically become the identity used by the flow.

## Recommended starting point

Start with the built-in **HTTP with Microsoft Entra ID** connector. This path does not require you to create your own Entra application. The signed-in Power Platform connection supplies delegated authentication.

Use the custom connector instructions later in this guide only if your environment does not expose the built-in connector, blocks it through data policies, or does not allow it to call the Microsoft Graph beta endpoint.

## Prerequisites

You need:

- Access to Microsoft Copilot Studio and Power Automate.
- A Microsoft 365 work account that can read the required users.
- Permission to create a connection using **HTTP with Microsoft Entra ID**.
- Delegated Microsoft Graph `User.Read.All` consent if required by your tenant.
- A SharePoint document library or OneDrive folder in which to save exports.

The skills endpoint is a Microsoft Graph beta endpoint and supports delegated permissions only:

```text
GET https://graph.microsoft.com/beta/users/{user-id}/profile/skills
```

Only confirmed People Skills are returned. Validate the integration regularly because beta APIs can change.

## 1. Test the built-in connector

Perform this test before building the complete agent flow.

1. Open Power Automate and create an **Instant cloud flow** with a manual trigger.
2. Add the built-in **HTTP with Microsoft Entra ID** action.
3. Create a new connection when prompted and sign in with the account that will own the production flow connection.
4. For both the Microsoft Entra resource URI and base resource URL, use:

  ```text
  https://graph.microsoft.com
  ```

  The field labels can differ slightly between connector versions.

5. Configure a `GET` request to:

  ```text
  https://graph.microsoft.com/v1.0/me?$select=id,displayName,userPrincipalName
  ```

6. Save and run the flow. Confirm that it returns HTTP 200 and your signed-in user details.
7. Replace the URL with the following, substituting your user object ID or user principal name:

  ```text
  https://graph.microsoft.com/beta/users/YOUR_USER/profile/skills?$select=id,displayName,proficiency,categories,createdDateTime,lastModifiedDateTime
  ```

8. Run the flow again.

An HTTP 200 response with an empty `value` array means authentication worked but that user has no confirmed skills. An HTTP 401 or 403 response usually means the connection lacks consent or your tenant blocks the operation. Ask an administrator to approve delegated `User.Read.All` for the connector if consent is required.

If both tests succeed, continue below. You do not need an app registration or custom connector.

## 2. Create the agent flow using the built-in connector

1. Open the Copilot Studio agent.
2. Go to **Tools** and select **Add a tool > New agent flow**. The exact labels can vary by Copilot Studio release.
3. Use the **When an agent calls the flow** trigger.
4. Add a required text input named `UserIdentifiers` with this description:

  ```text
  Comma-separated user principal names or Microsoft Entra user object IDs to export.
  ```

5. Add a Boolean input named `IncludeUsersWithoutSkills`, defaulting to `false`.
6. Initialize an array variable named `ExportRows`.
7. Split `UserIdentifiers` into an array. Select the trigger input from dynamic content, then use `split(..., ',')` in the expression editor.
8. Add **Apply to each** over the identifier array and use `trim(item())` inside the loop.
9. Add **HTTP with Microsoft Entra ID** to resolve the user with a `GET` request:

  ```text
  https://graph.microsoft.com/v1.0/users/{trimmed-identifier}?$select=id,displayName,userPrincipalName,mail,userType
  ```

10. Add another **HTTP with Microsoft Entra ID** action to retrieve skills with a `GET` request:

   ```text
   https://graph.microsoft.com/beta/users/{resolved-user-id}/profile/skills?$select=id,displayName,proficiency,categories,createdDateTime,lastModifiedDateTime
   ```

11. Add **Parse JSON** after each HTTP action. Generate each schema from a successful test response.
12. Add an inner **Apply to each** over the parsed skills response `value` array.
13. Append one object per skill to `ExportRows`, using the fields shown later in this guide.
14. Continue with **Create and store the CSV** and **Return data to Copilot**.

The flow runs only when the agent invokes the tool. Its HTTP actions use the delegated connection selected in the flow.

## Custom connector fallback

The custom connector steps below are optional. Use them only when the built-in connector test fails for a connector-specific reason that tenant consent cannot resolve.

## 3. Register an Entra application

1. Open the Microsoft Entra admin center.
2. Go to **Identity > Applications > App registrations**.
3. Select **New registration**.
4. Enter a name such as `Copilot People Skills Connector`.
5. Select the account type appropriate for your tenant.
6. For the redirect URI, choose **Web** and temporarily enter a placeholder HTTPS URL. Replace it with the redirect URL supplied by the custom connector later.
7. Select **Register**.
8. Record the **Application (client) ID** and **Directory (tenant) ID**.
9. Open **Certificates & secrets > Client secrets**.
10. Create a client secret and store its value securely. The value is shown only once.
11. Open **API permissions > Add a permission > Microsoft Graph > Delegated permissions**.
12. Add `User.Read.All`.
13. Grant administrator consent if your tenant requires it.

Do not place the client secret in this repository or in agent instructions.

## 2. Create the Microsoft Graph custom connector

1. Open Power Apps or Power Automate.
2. Go to **Custom connectors** and select **New custom connector > Create from blank**.
3. Name it `Microsoft 365 People Skills`.
4. On **General**, configure:

   - Scheme: `HTTPS`
   - Host: `graph.microsoft.com`
   - Base URL: `/`

5. On **Security**, select **OAuth 2.0**.
6. Select **Azure Active Directory** or **Microsoft Entra ID** as the identity provider.
7. Enter the client ID and client secret from the app registration.
8. Set the tenant ID to your tenant ID.
9. Set the resource URL and audience to:

   ```text
   https://graph.microsoft.com
   ```

10. Set the scope to:

    ```text
    User.Read.All
    ```

11. Save the connector. Copy the generated redirect URL from the connector.
12. Return to the Entra app registration and replace the placeholder redirect URI with this generated URL.
13. Save the app registration and custom connector.

## 3. Add connector operations

Create these operations on the custom connector's **Definition** page.

### Resolve a user

- Summary: `Resolve user`
- Operation ID: `ResolveUser`
- Method: `GET`
- URL template:

  ```text
  https://graph.microsoft.com/v1.0/users/{userIdentifier}?$select=id,displayName,userPrincipalName,mail,userType
  ```

Define `userIdentifier` as a required path parameter. It can be a user object ID or user principal name.

### Read a user's skills

- Summary: `Get confirmed People Skills`
- Operation ID: `GetPeopleSkills`
- Method: `GET`
- URL template:

  ```text
  https://graph.microsoft.com/beta/users/{userId}/profile/skills?$select=id,displayName,proficiency,categories,createdDateTime,lastModifiedDateTime
  ```

Define `userId` as a required path parameter.

### Optional: list users

Add this operation only if the agent should support tenant-wide exports:

- Summary: `List users`
- Operation ID: `ListUsers`
- Method: `GET`
- URL template:

  ```text
  https://graph.microsoft.com/v1.0/users?$select=id,displayName,userPrincipalName,mail,userType&$top=999
  ```

A tenant-wide flow must follow every `@odata.nextLink`. Start with selected-user exports because they are easier to control and less likely to hit flow limits.

## 4. Test the connector connection

1. Open the connector's **Test** page.
2. Select **New connection**.
3. Sign in with the account that will own the delegated connection.
4. Accept the requested permissions.
5. Test `ResolveUser` with your own user principal name.
6. Copy the returned user ID and test `GetPeopleSkills`.
7. Confirm that the response contains a `value` array. An empty array is valid when the user has no confirmed skills.

Resolve authentication or consent errors before building the flow.

## 5. Create an agent flow

1. Open the Copilot Studio agent.
2. Go to **Tools** and select **Add a tool > New agent flow**. The exact labels can vary by Copilot Studio release.
3. Use the **When an agent calls the flow** trigger.
4. Add a required text input named `UserIdentifiers`.
5. Describe it as:

   ```text
   Comma-separated user principal names or Microsoft Entra user object IDs to export.
   ```

6. Add a Boolean input named `IncludeUsersWithoutSkills`, defaulting to `false`.
7. Initialize an array variable named `ExportRows`.
8. Split `UserIdentifiers` into an array with this expression:

   ```text
   split(triggerBody()?['text'], ',')
   ```

   Use the trigger's actual dynamic-content token if Power Automate gives the input a different internal name.

9. Add an **Apply to each** action over the resulting array.
10. Inside the loop, trim the current identifier:

    ```text
    trim(item())
    ```

11. Call the custom connector's `ResolveUser` operation.
12. Pass the returned user ID to `GetPeopleSkills`.
13. Add another **Apply to each** over the skills response `value` array.
14. Append this object to `ExportRows` for every skill:

    ```json
    {
      "UserId": "<resolved user id>",
      "UserPrincipalName": "<resolved userPrincipalName>",
      "DisplayName": "<resolved displayName>",
      "Mail": "<resolved mail>",
      "UserType": "<resolved userType>",
      "SkillId": "<skill id>",
      "SkillDisplayName": "<skill displayName>",
      "Proficiency": "<skill proficiency>",
      "Categories": "<joined skill categories>",
      "CreatedDateTime": "<skill createdDateTime>",
      "LastModifiedDateTime": "<skill lastModifiedDateTime>"
    }
    ```

15. For `Categories`, use the expression below against the categories array from the current skill:

    ```text
    join(items('Apply_to_each_skill')?['categories'], '|')
    ```

16. Optionally append an empty-skill row when `IncludeUsersWithoutSkills` is true and the skills array is empty.
17. Add error handling for unresolved users and failed skill requests. Record the identifier and error, then continue processing the remaining users.

Rename loop actions before writing expressions so their expression names are predictable.

## 6. Create and store the CSV

1. Add **Create CSV table** after the loops.
2. Use `ExportRows` as the source.
3. Select **Automatic** columns initially. Use **Custom** columns if the output column order must exactly match the local Python exporter.
4. Add **Create file** for SharePoint or OneDrive.
5. Select the destination site and folder.
6. Use a timestamped filename such as:

   ```text
   people-skills-@{formatDateTime(utcNow(),'yyyyMMdd-HHmmss')}.csv
   ```

7. Use the CSV table output as the file content.
8. Add **Create sharing link for a file or folder**, or construct an organization-accessible SharePoint link according to your security policy.

Do not return the complete CSV content to the agent. Return a file link and summary counts instead.

## 7. Return data to Copilot

In **Respond to the agent**, add these outputs:

- `Status`: short success or partial-success text.
- `FileUrl`: link to the stored CSV file.
- `ExportedRowCount`: `length(variables('ExportRows'))`.
- `FailedUsers`: joined list of identifiers that could not be processed.

Example response:

```text
Export completed with 42 skill rows. Download: <FileUrl>
```

## 8. Configure the tool in Copilot Studio

Give the tool a clear name:

```text
Export Microsoft 365 People Skills
```

Use this description:

```text
Exports confirmed Microsoft 365 People Skills for explicitly supplied users. Use this tool when the user asks to export, download, report, or retrieve People Skills. Ask for user principal names or Entra object IDs when none are provided. Do not run a tenant-wide export unless the user explicitly requests it and is authorized.
```

Describe the `UserIdentifiers` input:

```text
Comma-separated user principal names or Entra object IDs. Preserve exactly what the user supplied.
```

Enable dynamic tool use so the agent can choose the tool from the user's request. Save and publish the agent.

## 9. Test from the agent

Try these prompts in the Copilot Studio test pane:

```text
Export People Skills for alex@contoso.com and jamie@contoso.com.
```

```text
Download the confirmed skills for user-object-id-here.
```

Verify that:

- The agent requests identifiers when they are missing.
- The flow runs only after an export request.
- Microsoft Graph returns only the intended users.
- The generated CSV opens correctly.
- The returned link is accessible to the requesting audience.
- A user with no confirmed skills is handled without failing the export.
- One failed user does not prevent other users from being exported.

## 10. Secure and operate the solution

- Use a dedicated flow-owner account rather than a personal maker account for production.
- Restrict access to the Copilot agent and export folder.
- Apply retention and sensitivity policies to exported People Skills data.
- Rotate the custom connector client secret before it expires.
- Monitor failed flow runs and Graph throttling responses.
- Keep batches at 20 requests or fewer when adding Microsoft Graph JSON batching.
- Review the beta endpoint after Microsoft Graph announcements or schema changes.

## Authentication behavior

The local Python script gets a delegated token interactively through Azure CLI or device code. Copilot Studio cannot run that local sign-in flow. Instead, the custom connector stores a delegated Power Platform connection created through OAuth.

When the agent invokes the flow, the flow normally uses the connection configured by the flow owner. This satisfies delegated authentication, but it does not automatically enforce the calling chat user's Graph permissions. Authorization should therefore be enforced through agent access, flow logic, and storage permissions.

If every chat user must access Graph strictly as themselves, use an API that implements Microsoft Entra on-behalf-of authentication and expose that API as the Copilot Studio tool. That is a different architecture from the flow-owner connection described in this guide.
