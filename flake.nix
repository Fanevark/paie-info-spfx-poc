{
  description = "A Nix-flake-based Node.js development environment";

  inputs = {
    nixpkgs.url = "github:nixos/nixpkgs/nixos-26.05";
  };

  outputs = { self , nixpkgs ,... }: let
    # system should match the system you are running on
    system = "x86_64-linux";
    pkgs = import nixpkgs { inherit system; };
  in {
    devShells.${system}.default = pkgs.mkShell {
    packages = with pkgs; [
      nodejs_26
    ];

    shellHook = ''
      export NPM_CONFIG_PREFIX="$PWD/.npm-global"
      export NPM_CONFIG_CACHE="$PWD/.npm-cache"
      export PATH="$NPM_CONFIG_PREFIX/bin:$PATH"

      mkdir -p "$NPM_CONFIG_PREFIX" "$NPM_CONFIG_CACHE"

      echo "SPFx development environment"
      echo "Node: $(node --version)"
      echo "npm:  $(npm --version)"
    '';
    };
  };
}