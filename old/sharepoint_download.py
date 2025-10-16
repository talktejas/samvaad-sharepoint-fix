from global_variables import (
    GDRIVE_FILE_ID_REGEX,
    InputMode,
    SHAREPOINT_USERNAME,
    SHAREPOINT_PASSWORD,
)
from office365.runtime.auth.authentication_context import AuthenticationContext
from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.user_credential import UserCredential


def download_file_from_sharepoint_shared_link(
    file_url, output_file_path, sharepoint_base_url
):
    print("Authenticating Sharepoint...")
    ctx_auth = AuthenticationContext(sharepoint_base_url)
    ctx_auth.acquire_token_for_user(SHAREPOINT_USERNAME, SHAREPOINT_PASSWORD)
    client = ClientContext(sharepoint_base_url, ctx_auth)
    print("Logged in...")

    print("Downloading file...")

    with open(output_file_path, "wb") as local_file:
        file = (
            client.web.get_file_by_guest_url(file_url)
            .download(local_file)
            .execute_query()
        )
    print("[OK] file has been downloaded into: {0}".format(output_file_path))
