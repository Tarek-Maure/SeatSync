from configparser import SectionProxy

from azure.identity.aio import ClientSecretCredential
from msgraph import GraphServiceClient
from msgraph.generated.groups.groups_request_builder import GroupsRequestBuilder
from msgraph.generated.groups.item.members.count.count_request_builder import CountRequestBuilder
from msgraph.generated.organization.organization_request_builder import OrganizationRequestBuilder
from msgraph.generated.users.users_request_builder import UsersRequestBuilder


class Graph:
    """Thin wrapper around the Microsoft Graph SDK using app-only (client credentials) auth."""

    def __init__(self, config: SectionProxy):
        self.settings = config
        self.client_credential = ClientSecretCredential(
            config["tenantId"], config["clientId"], config["clientSecret"]
        )
        self.app_client = GraphServiceClient(self.client_credential)  # type: ignore

    async def get_app_only_token(self) -> str:
        token = await self.client_credential.get_token("https://graph.microsoft.com/.default")
        return token.token

    async def get_users(self):
        """Return all users (follows paging)."""
        params = UsersRequestBuilder.UsersRequestBuilderGetQueryParameters(
            select=["displayName", "id", "mail"], orderby=["displayName"], top=100
        )
        config = UsersRequestBuilder.UsersRequestBuilderGetRequestConfiguration(query_parameters=params)
        page = await self.app_client.users.get(request_configuration=config)
        users = []
        while page:
            users.extend(page.value or [])
            if not page.odata_next_link:
                break
            page = await self.app_client.users.with_url(page.odata_next_link).get()
        return users

    async def get_groups(self):
        """Return all groups with their assigned licenses (follows paging)."""
        params = GroupsRequestBuilder.GroupsRequestBuilderGetQueryParameters(
            select=["id", "displayName", "assignedLicenses"], top=100
        )
        config = GroupsRequestBuilder.GroupsRequestBuilderGetRequestConfiguration(query_parameters=params)
        page = await self.app_client.groups.get(request_configuration=config)
        groups = []
        while page:
            groups.extend(page.value or [])
            if not page.odata_next_link:
                break
            page = await self.app_client.groups.with_url(page.odata_next_link).get()
        return groups

    async def get_group_members_count(self, group_id: str) -> int:
        config = CountRequestBuilder.CountRequestBuilderGetRequestConfiguration()
        config.headers.add("ConsistencyLevel", "eventual")
        result = await self.app_client.groups.by_group_id(group_id).members.count.get(
            request_configuration=config
        )
        return int(result or 0)

    async def get_licenses(self):
        result = await self.app_client.subscribed_skus.get()
        return result.value if result and result.value else []

    async def get_tenant_id(self) -> str:
        params = OrganizationRequestBuilder.OrganizationRequestBuilderGetQueryParameters(select=["id"])
        config = OrganizationRequestBuilder.OrganizationRequestBuilderGetRequestConfiguration(
            query_parameters=params
        )
        result = await self.app_client.organization.get(request_configuration=config)
        return result.value[0].id
