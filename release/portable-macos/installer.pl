#!/bin/sh
unset PERL5OPT PERL5LIB PERLLIB PERL_UNICODE PERLIO
exec /usr/bin/perl -x -- "$0" "$@"
#!perl
use strict;
use warnings;
use feature 'fc';
use Cwd qw(realpath);
use Digest::SHA qw(sha256_hex);
use Encode qw(decode FB_CROAK LEAVE_SRC);
use Errno qw(ENOENT EINTR);
use Fcntl qw(:DEFAULT :mode);
use File::Temp qw(tempdir);
use JSON::PP;
use POSIX qw(_exit uname);

my $json = JSON::PP->new->ascii->canonical->max_depth(12);
# PACKAGE PINS
my $schema = 'gridgrind-portable-macos-arm64-1';
my $root = '.gridgrind-install';
my $journal = '.gridgrind-install-removal';
my $lock = '.gridgrind-install.lock';
my $command = 'gridgrind';
my $stage_prefix = '.gridgrind-stage-';
my @private_names = ($root, $journal, $lock);
my %private_names = map { $_ => 1 } @private_names;
my $manifest_limit = 2 * 1024 * 1024;
my $journal_limit = 64 * 1024 * 1024;
my $byte_limit = 1024 ** 3;
my $sha = qr/[a-f0-9]{64}/;
my $version = qr/[0-9]+\.[0-9]+\.[0-9]+(?:[-+][A-Za-z0-9]+(?:[.+-][A-Za-z0-9]+)*)?/;
my $generation = qr/$version-$sha/;
my $launcher_target = qr/\Q$root\E\/generations\/$generation\/bin\/gridgrind/;
my ($bin, $bin_identity, $held_lock, $child, $activated);
my @scratch;
my %namespace_identities;

sub fail { die "$_[0]\n"; }
# Scalar arguments keep a failed Perl regex from disappearing in list context.
sub require_that ($$) { fail($_[1]) unless $_[0]; }
sub encode_record { return $json->encode($_[0]) . "\n"; }

sub file_info {
    my ($path) = @_;
    my @info = lstat $path;
    fail("Cannot inspect $path: $!") if !@info && $! != ENOENT;
    return \@info;
}

sub same_node {
    my ($first, $second) = @_;
    return @$first && @$second && $first->[0] == $second->[0] && $first->[1] == $second->[1];
}

sub names {
    my ($path) = @_;
    opendir my $directory, $path or fail("Cannot read directory $path: $!");
    $! = 0;
    my @items = grep { $_ ne '.' && $_ ne '..' } readdir $directory;
    fail("Cannot enumerate directory $path: $!") if $!;
    closedir $directory or fail("Cannot close directory $path: $!");
    return sort @items;
}

sub valid_caller_path {
    my ($path) = @_;
    return defined($path) && length($path) && length($path) <= 1024
        && decode('UTF-8', $path, FB_CROAK | LEAVE_SRC) !~ /\p{Cc}/;
}

sub local_apfs {
    my ($require_owners, @paths) = @_;
    my $df = capture(65536, 10, '/bin/df', '-P', @paths);
    my (undef, @rows) = split /\n/, $df;
    require_that(@rows == @paths, 'A local APFS filesystem is required.');
    my $mounts = capture(1024 * 1024, 10, '/sbin/mount');
    for my $row (@rows) {
        my ($device) = $row =~ m{\A(/dev/\S+)[ \t]+[0-9]+[ \t]};
        require_that(defined($device), 'A local APFS filesystem is required.');
        my ($attributes) = $mounts =~ /^\Q$device\E on [^\n]+ \(([^()\n]+)\)$/m;
        my %options = map { $_ => 1 } split /, /, ($attributes // '');
        require_that($options{apfs} && $options{local},
                     'A local APFS filesystem is required.');
        require_that(!$require_owners || !$options{noowners}, 'The installation path requires filesystem ownership enforcement.');
    }
}

sub check_directory_acl {
    my ($path, $leaf) = @_;
    local $ENV{LC_ALL} = 'C';
    my $listing = capture(8192, 10, '/bin/ls', '-ldne', $path);
    my ($header, @acl) = split /\n/, $listing;
    require_that(defined($header) && $header =~ /\Ad[rwxstST-]{9}[+@]? / && $listing =~ /\n\z/
                 && ($header !~ /\A\S+\+ / || @acl), "Cannot verify directory access control at $path.");
    if ($leaf) {
        require_that(!@acl, 'The installation directory must have no extended access control list.');
    } else {
        # Denials cannot grant namespace authority. Refuse grants and unrecognized ACL entries.
        require_that(!(grep { !/\A +[0-9]+: \S+(?: inherited)? deny [a-z_,]+\z/ } @acl),
                     "An installation path ancestor has an unsupported access control list at $path.");
    }
}

sub folded_component { return fc decode('UTF-8', $_[0], FB_CROAK | LEAVE_SRC); }

sub check_namespace {
    my ($directory) = @_;
    require_that(valid_caller_path($directory) && $directory =~ m{\A/[^/]+(?:/[^/]+)*\z}
                 && $directory !~ m{/(?:\.|\.\.)(?:/|\z)},
                 'Use an existing, canonical absolute installation directory.');
    my @parts = split '/', substr($directory, 1);
    require_that(!(grep {
                     my $name = folded_component($_);
                     $private_names{$name} || index($name, $stage_prefix) == 0;
                 } @parts),
                 'The installation path enters a reserved GridGrind directory.');
    my ($path, $parent) = ('/', undef);
    my (@identity, @mount_paths);
    my %devices;
    my $expected = $namespace_identities{$directory};
    for my $index (0 .. @parts) {
        my $info = file_info($path);
        require_that(@$info && S_ISDIR($info->[2]), 'The installation path contains a linked or non-directory component.');
        if (defined $parent) {
            # Check filesystem aliases as well as the literal spelling of the private names.
            require_that(!(grep { same_node($info, file_info("$parent/$_")) } @private_names),
                         'The installation path enters a reserved GridGrind directory.');
        }
        my $leaf = $index == @parts;
        if ($leaf && $directory eq $bin) {
            require_that($info->[4] == $< && !($info->[2] & 07022),
                         'The installation directory must be owned by your account and writable only by your account.');
        } else {
            # In a sticky shared directory, only the directory or entry owner can remove the
            # next component. Both owners are checked before using that component as a parent.
            require_that(($info->[4] == 0 || $info->[4] == $<)
                         && (!($info->[2] & 0022) || ($info->[2] & 01000)),
                         "An installation path ancestor has unsafe namespace permissions at $path.");
        }
        check_directory_acl($path, $leaf && $directory eq $bin);
        require_that(!$expected || same_node($expected->[$index], $info), 'The installation path changed during the operation.');
        push @identity, $info;
        push @mount_paths, $path unless $devices{$info->[0]}++;
        last if $leaf;
        my $part = $parts[$index];
        require_that((grep { $_ eq $part } names($path)) == 1,
                     'The installation directory is missing or uses an alias.');
        $parent = $path eq '/' ? '' : $path;
        $path = "$parent/$part";
    }
    require_that((realpath($directory) // '') eq $directory, 'Use the physical installation directory.');
    local_apfs(1, @mount_paths);
    $namespace_identities{$directory} //= \@identity;
    return $identity[-1];
}

sub check_bin {
    my $info = check_namespace($bin);
    $bin_identity //= $info;
    my %managed = (%private_names, $command => 1);
    for my $name (names($bin)) {
        require_that(!$managed{folded_component($name)} || $managed{$name}, 'An installation path has a conflicting spelling.');
    }
}

sub default_bin_exists {
    my ($home, $create) = @_;
    my $home_info = check_namespace($home);
    my $info = $home_info;
    my $parent = $home;
    for my $part ('.local', 'bin') {
        my $path = "$parent/$part";
        if (!@{file_info($path)}) {
            require_that(!(grep { folded_component($_) eq $part } names($parent)),
                         'The default installation directory has a conflicting spelling.');
            require_that(!(grep { $_->[4] != $< || ($_->[2] & 0022) } ($home_info, $info)),
                         'The default installation requires an account-owned parent with safe namespace permissions.');
            return 0 unless $create;
            check_namespace($parent);
            mkdir $path, 0700 or fail("Cannot create the default installation directory at $path: $!");
        }
        $info = check_namespace($path);
        $parent = $path;
    }
    return 1;
}

sub open_regular {
    my ($path, $before, $owned) = @_;
    require_that(@$before && S_ISREG($before->[2]), 'Expected an ordinary, unlinked file.');
    sysopen my $file, $path, O_RDONLY | O_NONBLOCK | O_NOFOLLOW or fail("Cannot open input: $!");
    my @after = stat $file;
    require_that(same_node($before, \@after) && S_ISREG($after[2])
                 && (!$owned || ($after[3] == 1 && $after[4] == $<)), 'The file identity changed or is not owned.');
    return $file;
}

sub read_bytes {
    my ($file, $limit) = @_;
    my $bytes = '';
    while (length $bytes < $limit) {
        my $remaining = $limit - length($bytes);
        my $count = sysread $file, my $buffer, $remaining < 65536 ? $remaining : 65536;
        next if !defined($count) && $! == EINTR;
        fail("Cannot read input: $!") unless defined($count);
        last unless $count;
        $bytes .= $buffer;
    }
    return $bytes;
}

sub read_record {
    my ($path, $limit) = @_;
    my $info = file_info($path);
    require_that(@$info && $info->[7] <= $limit, 'Missing or oversized portable metadata.');
    my $file = open_regular($path, $info, 1);
    my $bytes = read_bytes($file, $limit + 1);
    close $file or fail("Cannot close metadata: $!");
    require_that(length($bytes) <= $limit, 'Portable metadata exceeds the read limit.');
    my $record = eval { $json->decode($bytes) };
    require_that(ref($record) eq 'HASH' && encode_record($record) eq $bytes, 'Invalid portable metadata encoding.');
    return ($record, sha256_hex($bytes));
}

sub write_record {
    my ($path, $record) = @_;
    sysopen my $file, $path, O_WRONLY | O_CREAT | O_EXCL | O_NOFOLLOW, 0600
        or fail("Cannot create $path: $!");
    print {$file} encode_record($record) or fail("Cannot write $path: $!");
    close $file or fail("Cannot close $path: $!");
}

sub capture {
    my ($limit, $seconds, @arguments) = @_;
    pipe my $reader, my $writer or fail("Cannot open subprocess pipe: $!");
    $child = fork();
    fail("Cannot fork: $!") unless defined($child);
    if (!$child) {
        close $reader;
        open STDIN, '<', '/dev/null' or _exit(126);
        open STDOUT, '>&', $writer or _exit(126);
        close $writer;
        exec { $arguments[0] } @arguments or _exit(127);
    }
    close $writer;
    local $SIG{ALRM} = sub { fail('A portable installer subprocess timed out.'); };
    alarm $seconds;
    my $output = read_bytes($reader, $limit + 1);
    close $reader;
    require_that(length($output) <= $limit, 'A portable installer subprocess exceeded its output limit.');
    waitpid($child, 0) == $child or fail("Cannot wait for subprocess: $!");
    my $status = $?;
    undef $child;
    alarm 0;
    require_that($status == 0, "Portable installer subprocess failed ($arguments[0], status $status).");
    return $output;
}

sub private_scratch {
    my ($parent) = @_;
    check_namespace($parent);
    my ($path, $interrupted);
    {
        local $SIG{TERM} = local $SIG{INT} = sub { $interrupted = 1; };
        $path = tempdir($stage_prefix . 'XXXXXXXX', DIR => $parent);
        push @scratch, [$path, $parent, file_info($path)];
    }
    fail('The installer was interrupted.') if $interrupted;
    return $path;
}

# Only called for scratch directories created by this process and checked by inode.
sub clear_scratch {
    my ($directory) = @_;
    for my $name (names($directory)) {
        my $path = "$directory/$name";
        my $info = file_info($path);
        next unless @$info;
        if (S_ISDIR($info->[2])) {
            clear_scratch($path);
        } else {
            unlink $path or fail("Cannot unlink staging entry $path: $!");
        }
    }
    rmdir $directory or fail("Cannot remove staging directory $directory: $!");
}

sub copy_archive {
    my ($input, $stage) = @_;
    my $info = file_info($input);
    require_that(@$info && S_ISREG($info->[2]), 'The archive must be a regular file, without a symlink.');
    require_that($info->[7] == $pins->{archiveBytes}, 'The archive length differs from this installer.');
    my $parent = realpath($input =~ m{\A(.*)/[^/]+\z} && length($1) ? $1 : $input =~ m{\A/} ? '/' : '.');
    require_that(defined($parent) && valid_caller_path($parent), 'Cannot resolve the archive directory.');
    local_apfs(0, $parent);
    my $source = open_regular($input, $info, 0);
    require_that($info->[7] == (stat($source))[7], 'The archive length changed before copying.');
    my $copy = "$stage/archive.tar.gz";
    sysopen my $dest, $copy, O_WRONLY | O_CREAT | O_EXCL | O_NOFOLLOW, 0600 or fail("Cannot create staging archive: $!");
    local $SIG{ALRM} = sub { fail('Copying the local archive timed out.'); };
    alarm 120;
    my $left = $pins->{archiveBytes} + 1;
    while ($left > 0) {
        my $bytes = read_bytes($source, $left < 1024 * 1024 ? $left : 1024 * 1024);
        last unless length $bytes;
        print {$dest} $bytes or fail("Cannot copy archive: $!");
        $left -= length $bytes;
    }
    close $source or fail("Cannot close archive input: $!");
    close $dest or fail("Cannot close staging archive: $!");
    alarm 0;
    require_that($left == 1 && file_entry($copy)->[3] eq $pins->{archiveSha256},
                 'The private archive copy differs from this installer.');
    return $copy;
}

sub safe_member {
    my ($name) = @_;
    return length($name) <= 440 && $name =~ m{\A[A-Za-z0-9_+.-]+(?:/[A-Za-z0-9_+.-]+)*\z}
        && $name !~ m{(?:\A|/)\.{1,2}(?:/|\z)};
}

sub validate_entries {
    my ($entries, $max) = @_;
    require_that(ref($entries) eq 'HASH' && keys(%$entries) <= $max, 'Invalid portable inventory size.');
    my %seen;
    for my $name (sort keys %$entries) {
        my $entry = $entries->{$name};
        require_that(safe_member($name) && !$seen{lc $name}++ && ref($entry) eq 'ARRAY',
                     'Invalid or aliased portable inventory path.');
        require_that((@$entry == 2 && $entry->[0] eq 'd' && $entry->[1] =~ /\A(?:448|493)\z/)
                     || (@$entry == 4 && $entry->[0] eq 'f' && $entry->[1] =~ /\A(?:256|292|384|420|493)\z/
                         && $entry->[2] =~ /\A[0-9]{1,10}\z/ && $entry->[2] <= $byte_limit
                         && $entry->[3] =~ /\A$sha\z/), 'Invalid portable inventory entry.');
        if ($name =~ m{\A(.+)/[^/]+\z}) {
            require_that(ref($entries->{$1}) eq 'ARRAY' && $entries->{$1}[0] eq 'd',
                         'Portable inventory directory parent is absent.');
        }
    }
}

sub file_entry {
    my ($path, $info) = @_;
    $info //= file_info($path);
    require_that(@$info && $info->[7] <= $byte_limit, "Missing or oversized file at $path.");
    my $file = open_regular($path, $info, 1);
    my $digest = Digest::SHA->new(256);
    my $left = $info->[7] + 1;
    while ($left > 0) {
        my $bytes = read_bytes($file, $left < 1024 * 1024 ? $left : 1024 * 1024);
        last unless length $bytes;
        $digest->add($bytes);
        $left -= length $bytes;
    }
    close $file or fail("Cannot close $path: $!");
    require_that($left == 1, "File length changed at $path.");
    return ['f', $info->[2] & 07777, $info->[7], $digest->hexdigest];
}

sub directory_entry {
    my ($path, $device) = @_;
    $device //= $bin_identity->[0];
    my $info = file_info($path);
    require_that(@$info && S_ISDIR($info->[2]) && $info->[4] == $< && $info->[0] == $device,
                 "Expected an owned directory on the installation filesystem at $path.");
    return ['d', $info->[2] & 07777];
}

sub check_tree {
    my ($directory, $prefix, $expected, $partial, $remaining, $device) = @_;
    for my $name (names($directory)) {
        my $key = $prefix . $name;
        require_that(exists $expected->{$key}, 'An unexpected entry exists in the portable installation.');
        my $path = "$directory/$name";
        my $entry = $expected->{$key};
        my $actual = $entry->[0] eq 'd' ? directory_entry($path, $device) : file_entry($path);
        require_that(encode_record($actual) eq encode_record($entry), "Portable inventory differs at $path.");
        $remaining->{$key} = $actual;
        check_tree($path, "$key/", $expected, $partial, $remaining, $device) if $entry->[0] eq 'd';
    }
    require_that($partial || keys(%$remaining) == keys(%$expected), 'Portable inventory is incomplete.') if $prefix eq '';
}

sub exact_keys {
    my ($data, @keys) = @_;
    return ref($data) eq 'HASH' && keys(%$data) == @keys && !grep { !exists $data->{$_} } @keys;
}

sub identity { return {schema => $schema, binHex => unpack('H*', $bin)}; }

sub check_image {
    my ($path, $facts, $installed, $device) = @_;
    require_that(encode_record(directory_entry($path, $device)) eq encode_record(['d', 0755]), 'Invalid generation mode.');
    my ($manifest, $hash) = read_record("$path/manifest", $manifest_limit);
    require_that(exact_keys($manifest, qw(schema version jarSha256 entries)) && $hash eq $facts->{manifestSha256}
                 && $manifest->{schema} eq $schema && $manifest->{version} eq $facts->{version}
                 && $manifest->{jarSha256} eq $facts->{jarSha256}, 'Portable manifest identity differs.');
    my $entries = $manifest->{entries};
    validate_entries($entries, 4095);
    require_that(!exists($entries->{manifest}) && !exists($entries->{receipt})
                 && ref($entries->{'lib/gridgrind.jar'}) eq 'ARRAY'
                 && ($entries->{'lib/gridgrind.jar'}[3] // '') eq $facts->{jarSha256}, 'Invalid image inventory.');
    $entries->{manifest} = ['f', 0644, -s "$path/manifest", $hash];
    $entries->{receipt} = file_entry("$path/receipt") if $installed;
    require_that(!$installed || $entries->{receipt}[1] == 0600, 'Invalid generation receipt mode.');
    my %verified;
    check_tree($path, '', $entries, 0, \%verified, $device);
    return \%verified;
}

sub extract_and_verify {
    my ($archive, $directory, $device) = @_;
    capture(4096, 120, '/usr/bin/tar', '-xpkf', $archive, '--no-same-owner', '--no-acls', '--no-xattrs',
            '--no-fflags', '--no-mac-metadata', '-C', $directory);
    my $name = 'gridgrind-' . $pins->{version};
    my @roots = names($directory);
    require_that(@roots == 1 && $roots[0] eq $name, 'Unexpected portable archive root.');
    my $image = "$directory/$name";
    check_image($image, $pins, 0, $device);
    return $image;
}

sub smoke {
    my ($image, $stage) = @_;
    local %ENV = (HOME => $stage, TMPDIR => "$stage/", PATH => '/usr/bin:/bin', LC_ALL => 'C');
    my $output = capture(8192, 30, "$image/bin/gridgrind", 'version', '--format', 'structured');
    # The retained CLI emits one compact, newline-terminated version report. Require its exact field structure.
    my $string = qr/"(?:[^"\\\x00-\x1f]|\\(?:["\\\/bfnrt]|u[0-9a-fA-F]{4}))+"/;
    my $quoted_version = $json->encode($pins->{version});
    require_that($output =~ /\A\{"protocolVersion":1,"version":\Q$quoted_version\E,"description":$string,"documentRef":$string,"containerImageRef":$string\}\n\z/,
                 'The staged GridGrind version report differs from the package version or format.');
}

sub verify_selector {
    my ($target, $may_be_missing) = @_;
    my $info = file_info("$bin/$command");
    return if !@$info && $may_be_missing;
    require_that(@$info && defined($target) && S_ISLNK($info->[2]) && $info->[4] == $<
                 && (readlink("$bin/$command") // '') eq $target, 'The public command path is occupied or changed.');
}

sub state {
    my $root_info = file_info("$bin/$root");
    my $command_info = file_info("$bin/$command");
    if (!@$root_info) {
        verify_selector(undef, 1);
        return ({}, {}, undef);
    }
    my %owned = ($root => directory_entry("$bin/$root"));
    require_that($owned{$root}[1] == 0700, 'Invalid installation root mode.');
    my @children = names("$bin/$root");
    require_that("@children" eq 'generations owner', 'Unexpected installation root contents.');
    my ($owner) = read_record("$bin/$root/owner", 4096);
    require_that(encode_record($owner) eq encode_record(identity()), 'Installation ownership differs.');
    $owned{"$root/owner"} = file_entry("$bin/$root/owner");
    $owned{"$root/generations"} = directory_entry("$bin/$root/generations");
    require_that($owned{"$root/owner"}[1] == 0600 && $owned{"$root/generations"}[1] == 0700,
                 'Invalid private installation mode.');
    my %versions;
    my %targets;
    for my $id (names("$bin/$root/generations")) {
        require_that($id =~ /\A$generation\z/, 'Unknown installation generation.');
        my $relative = "$root/generations/$id";
        my $path = "$bin/$relative";
        $owned{$relative} = directory_entry($path);
        my ($receipt) = read_record("$path/receipt", 4096);
        require_that(exact_keys($receipt, qw(schema binHex version archiveSha256 manifestSha256 jarSha256))
                     && $receipt->{schema} eq $schema && $receipt->{binHex} eq identity()->{binHex}
                     && $receipt->{version} =~ /\A$version\z/ && length($receipt->{version}) <= 64
                     && $receipt->{archiveSha256} =~ /\A$sha\z/ && $receipt->{manifestSha256} =~ /\A$sha\z/
                     && $receipt->{jarSha256} =~ /\A$sha\z/ && $id eq "$receipt->{version}-$receipt->{archiveSha256}"
                     && !exists($versions{$receipt->{version}}), 'Invalid or conflicting installation receipt.');
        my $entries = check_image($path, $receipt, 1);
        $owned{"$relative/$_"} = $entries->{$_} for keys %$entries;
        $versions{$receipt->{version}} = $receipt;
        $targets{"$relative/bin/gridgrind"} = 1;
    }
    require_that(keys(%versions) > 0, 'The installation has no complete generation.');
    my $target;
    if (@$command_info) {
        require_that(S_ISLNK($command_info->[2]), 'The public command path is occupied.');
        $target = readlink "$bin/$command";
        require_that(defined($target) && $targets{$target}, 'The public command is not an owned selector.');
        verify_selector($target, 0);
    }
    return (\%owned, \%versions, $target);
}

sub acquire_lock {
    check_bin();
    my $interrupted;
    {
        local $SIG{TERM} = local $SIG{INT} = sub { $interrupted = 1; };
        mkdir "$bin/$lock", 0700 or fail("Cannot acquire installer lock $bin/$lock: $!");
        $held_lock = file_info("$bin/$lock");
    }
    fail('The installer was interrupted.') if $interrupted;
}

sub publish_absent {
    my ($from, $to) = @_;
    check_bin();
    require_that(!@{file_info($to)}, "Publication destination is occupied at $to.");
    # Perl rename targets the exact pathname. The held lock serializes cooperating mutators.
    rename $from, $to or fail("Cannot publish $to: $!");
}

sub journal_data {
    my ($entries, $target) = @_;
    my $data = { %{identity()}, selector => $target, entries => $entries };
    return {data => $data, sha256 => sha256_hex(encode_record($data))};
}

sub install {
    my ($archive, $home) = @_;
    my $bin_exists = !defined($home) || default_bin_exists($home, 0);
    if ($bin_exists) {
        check_bin();
        require_that(!@{file_info("$bin/$journal")}, 'A removal journal exists. Resume uninstall first.');
        if (@{file_info("$bin/$command")}) {
            require_that(@{file_info("$bin/$root")}, 'The public command path is occupied.');
            my $target = readlink "$bin/$command";
            require_that(defined($target) && $target =~ /\A$launcher_target\z/, 'The public command path is occupied.');
        }
    }
    my $stage = private_scratch('/private/tmp');
    my $copy = copy_archive($archive, $stage);
    my $expanded = "$stage/expanded";
    mkdir $expanded, 0700 or fail("Cannot prepare extraction directory: $!");
    my $stage_device = file_info($stage)->[0];
    my $verified_image = extract_and_verify($copy, $expanded, $stage_device);
    smoke($verified_image, $stage);
    default_bin_exists($home, 1) unless $bin_exists;
    acquire_lock();
    require_that(!@{file_info("$bin/$journal")}, 'A removal journal exists. Resume uninstall first.');
    my ($owned, $versions, $old) = state();
    my $id = "$pins->{version}-$pins->{archiveSha256}";
    my $relative = "$root/generations/$id";
    my $target = "$relative/bin/gridgrind";
    my $existing = $versions->{$pins->{version}};
    my $receipt = { %{identity()}, map { $_ => $pins->{$_} } qw(version archiveSha256 manifestSha256 jarSha256) };
    if ($existing) {
        require_that(encode_record($existing) eq encode_record($receipt), 'Different bytes already own this version.');
        return if defined($old) && $old eq $target;
    }
    my $construction = private_scratch($bin);
    if (!$existing) {
        my $image;
        if ($stage_device == $bin_identity->[0]) {
            $image = "$construction/image";
            rename $verified_image, $image or fail("Cannot move staged image to construction directory: $!");
        } else {
            my $destination = "$construction/expanded";
            mkdir $destination, 0700 or fail("Cannot prepare destination extraction directory: $!");
            $image = extract_and_verify($copy, $destination);
        }
        write_record("$image/receipt", $receipt);
        my $entries = check_image($image, $receipt, 1);
        my %complete = (%$owned, $root => ['d', 0700], "$root/generations" => ['d', 0700], $relative => ['d', 0755]);
        $complete{"$relative/$_"} = $entries->{$_} for keys %$entries;
        if (!keys %$owned) {
            my $new_root = "$construction/$root";
            mkdir $new_root, 0700 or fail("Cannot prepare ownership root: $!");
            mkdir "$new_root/generations", 0700 or fail("Cannot prepare generations: $!");
            write_record("$new_root/owner", identity());
            $complete{"$root/owner"} = file_entry("$new_root/owner");
            require_that(length(encode_record(journal_data(\%complete, $target))) <= $journal_limit,
                         'Installation would exceed the removal inventory limit.');
            rename $image, "$new_root/generations/$id" or fail("Cannot complete first generation: $!");
            verify_selector(undef, 1);
            publish_absent($new_root, "$bin/$root");
        } else {
            require_that(length(encode_record(journal_data(\%complete, $target))) <= $journal_limit,
                         'Installation would exceed the removal inventory limit.');
            publish_absent($image, "$bin/$relative");
        }
    }
    check_bin();
    my (undef, $current, $selector) = state();
    require_that((!defined($old) && !defined($selector)) || (defined($old) && defined($selector) && $old eq $selector),
                 'The selector changed before activation.');
    require_that(encode_record($current->{$pins->{version}}) eq encode_record($receipt), 'Generation changed before activation.');
    my $next = "$construction/selector";
    symlink $target, $next or fail("Cannot prepare the command selector: $!");
    check_bin();
    verify_selector($old, !defined($old));
    my $interrupted;
    {
        local $SIG{TERM} = local $SIG{INT} = sub { $interrupted = 1; };
        rename $next, "$bin/$command" or fail("Cannot activate the GridGrind command: $!");
        $activated = 1;
    }
    fail('The installer was interrupted.') if $interrupted;
    verify_selector($target, 0);
    check_image("$bin/$relative", $receipt, 1);
}

sub uninstall {
    acquire_lock();
    my $journal_path = "$bin/$journal";
    if (!@{file_info($journal_path)}) {
        my ($entries, undef, $target) = state();
        return unless keys %$entries;
        my $record = journal_data($entries, $target);
        require_that(length(encode_record($record)) <= $journal_limit, 'Removal inventory exceeds the journal limit.');
        my $stage = private_scratch($bin);
        write_record("$stage/removal", $record);
        publish_absent("$stage/removal", $journal_path);
    }
    my ($record, $journal_digest) = read_record($journal_path, $journal_limit);
    require_that(exact_keys($record, qw(data sha256)) && $record->{sha256} eq sha256_hex(encode_record($record->{data}))
                 && file_entry($journal_path)->[1] == 0600, 'Invalid removal journal.');
    my $data = $record->{data};
    require_that(exact_keys($data, qw(schema binHex selector entries)) && $data->{schema} eq $schema
                 && $data->{binHex} eq identity()->{binHex}, 'Removal journal belongs to another installation.');
    my $entries = $data->{entries};
    validate_entries($entries, $journal_limit);
    require_that(exists($entries->{$root}) && !(grep { $_ ne $root && index($_, "$root/") != 0 } keys %$entries),
                 'Removal journal contains a non-installation path.');
    my $target = $data->{selector};
    require_that(!defined($target) || ($target =~ /\A$launcher_target\z/ && exists $entries->{$target}),
                 'Invalid selector in removal journal.');
    my %present;
    if (@{file_info("$bin/$root")}) {
        my $actual = directory_entry("$bin/$root");
        require_that(encode_record($actual) eq encode_record($entries->{$root}), 'Removal root identity differs.');
        $present{$root} = $actual;
        check_tree("$bin/$root", "$root/", $entries, 1, \%present);
    }
    check_bin();
    verify_selector($target, 1);
    require_that(%present || !@{file_info("$bin/$command")}, 'A selector survives without its removal root.');
    if (@{file_info("$bin/$command")}) {
        unlink "$bin/$command" or fail("Cannot unlink the GridGrind selector: $!");
    }
    for my $path (reverse sort keys %present) {
        if ($present{$path}[0] eq 'd') {
            rmdir "$bin/$path" or fail("Cannot remove empty installation directory $bin/$path: $!");
        } else {
            unlink "$bin/$path" or fail("Cannot remove installation file $bin/$path: $!");
        }
    }
    check_bin();
    require_that(!@{file_info("$bin/$root")} && !@{file_info("$bin/$command")}
                 && file_entry($journal_path)->[3] eq $journal_digest, 'Removal state changed before journal retirement.');
    unlink $journal_path or fail("Cannot retire the removal journal: $!");
}

sub usage {
    print <<'HELP';
Usage: /bin/sh ./install-gridgrind-macos-arm64.sh --archive FILE [--install-dir ABSOLUTE_DIR]
       /bin/sh ./install-gridgrind-macos-arm64.sh --uninstall [--install-dir ABSOLUTE_DIR]
       /bin/sh ./install-gridgrind-macos-arm64.sh --help
The install directory defaults to $HOME/.local/bin. The installer creates
missing default directories in a qualified home. A custom directory must be
an existing owned local APFS directory outside GridGrind private state.
Finish GridGrind jobs before uninstalling. A saved installer can remove its supported schema offline.
HELP
}

sub parse_arguments {
    my %arguments;
    while (@ARGV) {
        my $flag = shift @ARGV;
        return unless $flag =~ /\A--(?:archive|install-dir|uninstall)\z/ && !exists $arguments{$flag};
        if ($flag eq '--uninstall') {
            $arguments{$flag} = 1;
        } else {
            return unless @ARGV && $ARGV[0] !~ /\A--/;
            $arguments{$flag} = shift @ARGV;
        }
    }
    return unless exists($arguments{'--archive'}) != exists($arguments{'--uninstall'});
    return \%arguments;
}

sub print_command {
    print "GridGrind command: $bin/$command\n";
    for my $directory (split /:/, ($ENV{PATH} // ''), -1) {
        $directory = '.' if $directory eq '';
        my $other = "$directory/$command";
        next unless -f $other && -x _;
        return if (realpath($directory) // '') eq $bin;
        last;
    }
    print "Use the absolute command path above, or put its directory first in your shell's PATH.\n";
}

if (@ARGV == 1 && $ARGV[0] eq '--help') { usage(); exit 0; }
my $arguments = parse_arguments();
if (!$arguments) { print STDERR "Specify one installer mode. Run with --help for usage.\n"; exit 2; }
my $home = exists($arguments->{'--install-dir'}) ? undef : ($ENV{HOME} // '');
$bin = $arguments->{'--install-dir'} // "$home/.local/bin";
my $error;
umask 0077;
{
    local $SIG{TERM} = local $SIG{INT} = sub { fail('The installer was interrupted.'); };
    eval {
        my ($os, undef, undef, undef, $arch) = uname();
        require_that($os eq 'Darwin' && $arch eq 'arm64'
                     && capture(16, 10, '/usr/sbin/sysctl', '-n', 'sysctl.proc_translated') eq "0\n",
                     'A native Apple Silicon macOS shell is required.');
        require_that(valid_caller_path($bin), 'Invalid installation directory path.');
        if ($arguments->{'--uninstall'}) {
            uninstall() if !defined($home) || default_bin_exists($home, 0);
            print "GridGrind is absent from $bin.\n";
        } else {
            my $input = $arguments->{'--archive'};
            require_that(valid_caller_path($input), 'Invalid archive path.');
            require_that($pins->{schema} eq $schema && $pins->{version} =~ /\A$version\z/
                         && length($pins->{version}) <= 64 && $pins->{archiveBytes} > 0 && $pins->{archiveBytes} <= $byte_limit
                         && !(grep { ($pins->{$_} // '') !~ /\A$sha\z/ } qw(archiveSha256 manifestSha256 jarSha256)),
                         'Unsupported installer pins.');
            install($input, $home);
            print_command();
        }
        1;
    } or $error = $@ || 'Unknown portable installer failure.';
}
sub stop_subprocess {
    alarm 0;
    if ($child) {
        kill 'KILL', $child;
        waitpid($child, 0);
        undef $child;
    }
}

stop_subprocess();
$SIG{TERM} = $SIG{INT} = 'IGNORE';
for my $scratch (reverse @scratch) {
    my ($path, $parent, $before) = @$scratch;
    my $clean = eval {
        check_namespace($parent);
        require_that(same_node($before, file_info($path)), "Staging identity changed at $path.");
        clear_scratch($path);
        1;
    };
    $error .= "Could not clear staging at $path. $@" unless $clean;
    stop_subprocess();
}
if ($held_lock) {
    my $released = eval {
        check_bin();
        require_that(same_node($held_lock, file_info("$bin/$lock")), 'The installer lock identity changed.');
        rmdir "$bin/$lock" or fail("Cannot remove installer lock: $!");
        1;
    };
    $error .= "Could not release installer lock $bin/$lock. $@" unless $released;
    stop_subprocess();
}
if ($error) {
    print STDERR 'GridGrind activation occurred before this failure. ' if $activated;
    print STDERR $error;
    exit 1;
}
exit 0;
