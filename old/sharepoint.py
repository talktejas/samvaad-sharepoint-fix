from office365.sharepoint.client_context import ClientContext
from office365.runtime.auth.client_credential import ClientCredential

def download_file_from_sharepoint_shared_link(file_url, output_file_path, sharepoint_base_url):
    client_id = "ab492690-0f4e-4045-99c8-efbf59097421"
    client_secret = "3954bb07-ead5-4e60-8785-0f529686f9e9"

    # Authenticate using app-only credentials
    ctx = ClientContext(sharepoint_base_url).with_credentials(
        ClientCredential(client_id, client_secret)
    )

    print("Logged in with modern auth...")

    with open(output_file_path, "wb") as local_file:
        file = (
            ctx.web.get_file_by_guest_url(file_url)
            .download(local_file)
            .execute_query()
        )
    print(f"[OK] File has been downloaded into: {output_file_path}")

if __name__ == "__main__":
    # Test with the provided URL
    test_url = "https://srmd.sharepoint.com/:u:/s/HindiTeam/EZRigzPaJXRIh8XOi9RNca8BkEtjeNe0LvXUjf9pNAcMDw?e=WphTbT"
    output_path = "./downloaded_file.bin"
    sharepoint_base = "https://srmd.sharepoint.com/sites/HindiTeam"
    
    download_file_from_sharepoint_shared_link(test_url, output_path, sharepoint_base)