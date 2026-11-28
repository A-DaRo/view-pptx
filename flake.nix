{
  description = "view-pptx: PowerPoint slide shows in ephemeral Windows VMs";

  # The QEMU machine type in view_pptx.py (MACHINE) must exist in this nixpkgs' QEMU, and a saved
  # state only loads into the QEMU it was captured with: re-run `view-pptx-setup capture` after
  # updating this input.
  inputs.nixpkgs.url = "github:NixOS/nixpkgs/nixos-unstable";

  outputs = { self, nixpkgs }:
    let
      system = "x86_64-linux";
      pkgs = nixpkgs.legacyPackages.${system};
    in
    {
      packages.${system} = rec {
        view-pptx = pkgs.callPackage ./package.nix { };
        default = view-pptx;
      };

      # Home Manager: imports = [ view-pptx.homeManagerModules.default ];
      homeManagerModules.default = { pkgs, ... }: {
        home.packages = [ self.packages.${pkgs.stdenv.hostPlatform.system}.view-pptx ];
      };

      # NixOS: imports = [ view-pptx.nixosModules.default ];
      nixosModules.default = { pkgs, ... }: {
        environment.systemPackages = [ self.packages.${pkgs.stdenv.hostPlatform.system}.view-pptx ];
      };
    };
}
