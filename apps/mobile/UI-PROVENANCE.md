# Mobile UI attribution

The Android client draws on the navigation and visual conventions of
[dsh-Go](https://github.com/ccch1mneyyy/dsh-Go) at commit
`1c5b220093295f8d069f6bfb06d8b4fc97b9e9c2`. BigDogOffice implements the interface
in uni-app with its own components, icons, branding and interaction code.

The Flutter application is licensed under AGPL-3.0. BigDogOffice distributes
its uni-app implementation. The separately reused TypeScript transport uses
the MIT license, with source and license details in
[`packages/remote-core/UPSTREAM.md`](../../packages/remote-core/UPSTREAM.md).

## December 2026 mobile review

The [DSH Go 2.3.2 review](https://github.com/ccch1mneyyy/dsh-Go/releases/tag/v2.3.2)
informed visible-session refresh, network change handling, history pagination
and delivery checks. The mobile and desktop changes use the existing Vue, Android
and TypeScript clients. They do not add the upstream app runtime or artwork.
