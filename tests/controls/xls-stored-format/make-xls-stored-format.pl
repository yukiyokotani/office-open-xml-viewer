#!/usr/bin/perl
# Writes xls-stored-format.xls: which number format does Excel draw for a chart
# part linked to its source, when BRAI.ifmt (MS-XLS 2.4.29) and the cells differ?
#
# Needs Spreadsheet::WriteExcel 2.40 (CPAN). That module always writes ifmt 0,
# so the three overrides below set what this control is about; every record
# keeps its size and order.
use strict;
use warnings;
use Spreadsheet::WriteExcel;
use Spreadsheet::WriteExcel::Chart;

my $out = shift or die "usage: $0 OUT.xls\n";

{
    no warnings 'redefine';
    my $store_ai = \&Spreadsheet::WriteExcel::Chart::_store_ai;
    # The ifmt of the values (1) and categories (2) of a series. Text and title
    # links have id 0. fUnlinkedIfmt stays clear: every part is linked.
    *Spreadsheet::WriteExcel::Chart::_store_ai = sub {
        my ( $self, $id, $type, $formula, $ifmt ) = @_;
        my $stored = $self->{_control_ifmt}{$id};
        if ( $type == 2 && defined $stored ) {
            $ifmt = ref $stored ? $stored->{_num_format} : $stored;
            die "format id not resolved: $ifmt" if $ifmt !~ /^\d+$/;
        }
        $store_ai->( $self, $id, $type, $formula, $ifmt );
    };
    # AxcExt with fDateAxis and fAutoDate clear: always a category axis, so
    # every category keeps its label.
    *Spreadsheet::WriteExcel::Chart::_store_axcext = sub {
        my $self = shift;
        $self->_append( pack( 'vv', 0x1062, 18 ),
            pack( 'v9', 0, 0, 1, 0, 1, 0, 0, 0, 0x006F ) );
    };
}

my $book = Spreadsheet::WriteExcel->new($out) or die "cannot write $out: $!";

# Each format names itself in the label it draws.
my %code;
for my $tag (qw(stored first blank next row column)) {
    $code{"$tag date"}     = "\"$tag \"yyyy\\-mm\\-dd";
    $code{"$tag percent"}  = "\"$tag \"0%";
    $code{"$tag currency"} = "\"$tag \$\"0.00";
}
my %format;
sub format_of {
    my $name = shift;
    return $format{$name} ||= $book->add_format(
        num_format => $name eq 'general' ? 0 : $code{$name} );
}
my $bold = $book->add_format( bold => 1 );
my $wrap = $book->add_format( text_wrap => 1, valign => 'top' );

# [sheet, title, options]. Data is in A5:B9; "stored" is BRAI.ifmt of the part
# under test: the categories (A) unless "values" is set (B).
my $undefined = 370;    # no FORMAT record and no built-in format has this id
my @cases = (
    [ '0', 'Case 0: first cell present, stored date differs',
        { first => 'first date', stored => 'stored date' } ],
    [ '1', 'Case 1: first cell without a record, stored date',
        { stored => 'stored date' } ],
    [ '2a', 'Case 2a: first cell BLANK with a date XF, stored date differs',
        { blank => 'blank date', stored => 'stored date' } ],
    [ '2b', 'Case 2b: first cell BLANK with General, stored date',
        { blank => 'general', stored => 'stored date' } ],
    [ '3a', 'Case 3a: first value without a record, stored percent',
        { values => 'percent', stored => 'stored percent' } ],
    [ '3b', 'Case 3b: first value without a record, stored currency',
        { values => 'currency', stored => 'stored currency' } ],
    [ '4a', 'Case 4a: first cell without a record, column has a date XF',
        { column => 'column date', stored => 'stored date' } ],
    [ '4b', 'Case 4b: first cell without a record, row has a date XF',
        { row => 'row date', stored => 'stored date' } ],
    [ '5a', "Case 5a: first cell without a record, stored id $undefined undefined",
        { stored => $undefined } ],
    [ '5b', "Case 5b: first cell present, stored id $undefined undefined",
        { first => 'first date', stored => $undefined } ],
);

for my $case (@cases) {
    my ( $id, $title, $o ) = @$case;
    my $sheet = $book->add_worksheet("Case $id");
    my $kind = $o->{values} || 'date';

    # Formats of a whole column or row come first: later cells have their own.
    $sheet->set_column( 0, 1, 24 );
    $sheet->set_column( 0, 0, 24, format_of( $o->{column} ) ) if $o->{column};
    $sheet->set_row( 4, undef, format_of( $o->{row} ) ) if $o->{row};

    $sheet->write_string( 0, 0, $title, $bold );
    $sheet->write_string( 3, 0, 'categories', $bold );
    $sheet->write_string( 3, 1, 'values',     $bold );
    for my $point ( 0 .. 4 ) {
        my $row = 4 + $point;
        my $value = $kind eq 'percent' ? 0.1 * ( $point + 1 ) : $point + 1;
        if ( $o->{values} ) {
            $sheet->write_string( $row, 0, "item " . ( $point + 1 ) );
            $sheet->write_number( $row, 1, $value, format_of("next $kind") )
              if $point;
            next;
        }
        # An explicit General, or case 4b's row format would reach the values.
        $sheet->write_number( $row, 1, $value, format_of('general') );
        my $date = 45000 + $point;
        if ( $point ) {
            $sheet->write_number( $row, 0, $date, format_of('next date') );
        }
        elsif ( $o->{first} ) {
            $sheet->write_number( $row, 0, $date, format_of( $o->{first} ) );
        }
        elsif ( $o->{blank} ) {
            $sheet->write_blank( $row, 0, format_of( $o->{blank} ) );
        }
    }

    # The FORMAT record of the stored id exists even where no cell of the
    # chart's range uses it.
    if ( ref( my $stored = $o->{stored} ) || $o->{stored} !~ /^\d+$/ ) {
        $sheet->write_string( 1, 0, 'stored format, on another cell:' );
        $sheet->write_number( 1, 1, $kind eq 'date' ? 45000 : 1, format_of($stored) );
    }

    my $chart = $book->add_chart( type => 'column', embedded => 1 );
    $chart->add_series(
        name       => 'values',
        categories => "='Case $id'!\$A\$5:\$A\$9",
        values     => "='Case $id'!\$B\$5:\$B\$9",
    );
    $chart->set_title( name => $title );
    $chart->set_legend( position => 'none' );
    $chart->{_control_ifmt}{ $o->{values} ? 1 : 2 } =
      $o->{stored} =~ /^\d+$/ ? $o->{stored} : format_of( $o->{stored} );
    $sheet->insert_chart( 10, 0, $chart, 0, 0, 1.7, 1.2 );

    $sheet->set_landscape();
    $sheet->fit_to_pages( 1, 1 );
}
$book->close() or die "cannot write $out: $!";
