import re

# Improved regex for social media handles + URLs
social_pattern = re.compile(r"""
(
    # @handles like @username
    @[\w.]{1,30}

  | # Social media URLs (http/https optional, www optional, including subdomains and paths)
    (?:https?://)?(?:www\.)?
    (?:twitter|x|instagram|ig|tiktok|tt|facebook|fb|linkedin|lnkd|
       snapchat|sc|youtube|yt|pinterest|pin|reddit|rdt|threads|
       mastodon|tumblr|tmb|weibo|vk)
    \.[a-z]{2,3}(?:[^\s]*)?

  | # Mentions like "Twitter @user" or "Instagram myprofile"
    (?:twitter|x|instagram|ig|tiktok|tt|facebook|fb|linkedin|lnkd|
       snapchat|sc|youtube|yt|pinterest|pin|reddit|rdt|threads|
       mastodon|tumblr|tmb|weibo|vk)\s*@?\w+
)
""", re.VERBOSE | re.IGNORECASE)

# Example usage
text = """
Follow me @coder_dev
Check twitter.com/coder123
IG: @cool.life
Find me on linkedin.com/in/johndoe
YouTube: youtube.com/c/MyChannel
Snap: sc.com/funny.snap
Reddit: reddit.com/u/someuser
Threads handle: @meta_guy
Mastodon: mastodon.social/@fedi_user
Link: https://www.linkedin.com/in/aaron-thomas-software-developer/
"""

cleaned = re.sub(social_pattern, "", text)
print(cleaned)
