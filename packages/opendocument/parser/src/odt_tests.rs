use super::*;
use crate::package::tests::{manifest, package_bytes, ODT};
use crate::package::PackageLimits;
use docx_model::{CellElement, DocTable, TextBoxBlockWire};
use ooxml_common::resource::OoxmlFormat;

const NS: &str = r##"xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:style="urn:oasis:names:tc:opendocument:xmlns:style:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" xmlns:table="urn:oasis:names:tc:opendocument:xmlns:table:1.0" xmlns:fo="urn:oasis:names:tc:opendocument:xmlns:xsl-fo-compatible:1.0" xmlns:svg="urn:oasis:names:tc:opendocument:xmlns:svg-compatible:1.0" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0" xmlns:draw="urn:oasis:names:tc:opendocument:xmlns:drawing:1.0" xmlns:officeooo="http://openoffice.org/2009/office" xmlns:xlink="http://www.w3.org/1999/xlink""##;
const FACES: &str = r##"<office:font-face-decls><style:font-face style:name="Serif" svg:font-family="'Liberation Serif'" style:font-family-generic="roman"/><style:font-face style:name="Sans" svg:font-family="'Liberation Sans', Arial" style:font-family-generic="swiss"/><style:font-face style:name="Mincho" svg:font-family="'Hiragino Mincho ProN'" style:font-family-generic="system"/></office:font-face-decls>"##;

#[derive(Default)]
struct Fixture<'a> {
    styles: &'a str,
    automatic: &'a str,
    /// Automatic styles of styles.xml (page layouts and master-page styles).
    styles_automatic: &'a str,
    /// Extra master pages after "Standard".
    masters: &'a str,
    /// Content of the "Standard" master page.
    master: &'a str,
    /// Extra attributes of the "Standard" page layout properties.
    page: &'a str,
    /// Children of the "Standard" page layout (header-style, ...).
    page_children: &'a str,
    body: &'a str,
    files: &'a [(&'a str, &'a [u8])],
}

fn read_fixture(fixture: Fixture<'_>) -> Document {
    read_fixture_resources(fixture).0
}

fn read_fixture_resources(fixture: Fixture<'_>) -> (Document, Vec<OwnedDocumentResource>) {
    try_read_fixture(fixture).unwrap()
}

fn try_read_fixture(
    fixture: Fixture<'_>,
) -> Result<(Document, Vec<OwnedDocumentResource>), String> {
    read(&fixture_package(fixture))
}

fn try_read_fixture_within(
    fixture: Fixture<'_>,
    limit: usize,
) -> Result<(Document, Vec<OwnedDocumentResource>), String> {
    read_within(&fixture_package(fixture), limit)
}

fn fixture_package(fixture: Fixture<'_>) -> OdfPackage {
    let styles = format!(
        r##"<office:document-styles {NS} office:version="1.3">{FACES}<office:styles><style:default-style style:family="paragraph"><style:paragraph-properties style:tab-stop-distance="1.25cm"/><style:text-properties style:font-name="Serif" fo:font-size="12pt" style:font-name-asian="Mincho" style:font-size-asian="10.5pt" style:font-name-complex="Serif" style:font-size-complex="12pt"/></style:default-style>{}</office:styles><office:automatic-styles><style:page-layout style:name="pm1"><style:page-layout-properties fo:page-width="210mm" fo:page-height="297mm" fo:margin-top="20mm" fo:margin-bottom="20mm" fo:margin-left="25mm" fo:margin-right="25mm"{}/>{}</style:page-layout>{}</office:automatic-styles><office:master-styles><style:master-page style:name="Standard" style:page-layout-name="pm1">{}</style:master-page>{}</office:master-styles></office:document-styles>"##,
        fixture.styles,
        fixture.page,
        fixture.page_children,
        fixture.styles_automatic,
        fixture.master,
        fixture.masters,
    );
    let content = format!(
        r##"<office:document-content {NS} office:version="1.3">{FACES}<office:automatic-styles>{}</office:automatic-styles><office:body><office:text>{}</office:text></office:body></office:document-content>"##,
        fixture.automatic, fixture.body
    );
    let files = [
        ("META-INF/manifest.xml", manifest(ODT, "")),
        ("styles.xml", styles),
        ("content.xml", content),
    ];
    let mut files: Vec<(&str, &[u8])> = files
        .iter()
        .map(|(name, body)| (*name, body.as_bytes()))
        .collect();
    files.extend(fixture.files.iter().copied());
    let bytes = package_bytes(ODT, &files);
    OdfPackage::open(
        bytes,
        OoxmlFormat::Docx,
        PackageLimits::default(),
        &MEDIA_TYPES,
    )
    .unwrap()
}

fn paragraphs(elements: &[BodyElement]) -> Vec<&DocParagraph> {
    elements
        .iter()
        .filter_map(|element| match element {
            BodyElement::Paragraph(paragraph) => Some(paragraph.as_ref()),
            _ => None,
        })
        .collect()
}

fn texts(paragraph: &DocParagraph) -> Vec<String> {
    paragraph
        .runs
        .iter()
        .map(|run| match run {
            DocRun::Text(text) => text.text.clone(),
            DocRun::Break { .. } => "<br>".into(),
            DocRun::Field(field) => format!("<{}>", field.field_type),
            DocRun::Image(_) => "<image>".into(),
            DocRun::Shape(_) => "<shape>".into(),
            DocRun::AnchorHost(_) => "<host>".into(),
            _ => "?".into(),
        })
        .collect()
}

fn text_runs(paragraph: &DocParagraph) -> Vec<&TextRun> {
    paragraph
        .runs
        .iter()
        .filter_map(|run| match run {
            DocRun::Text(text) => Some(text.as_ref()),
            _ => None,
        })
        .collect()
}

#[test]
fn untagged_styles_resolve_no_language_attribute() {
    // A cascade build notes whether any style sets a language attribute, so
    // text whose styles name none does no language lookups at all.
    let automatic = r#"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"#;
    let before = crate::style::LANGUAGE_LOOKUPS.with(|count| count.get());
    let document = read_fixture(Fixture {
        automatic,
        body: r#"<text:p><text:span text:style-name="B">a漢</text:span>b<text:page-number>1</text:page-number></text:p>"#,
        ..Fixture::default()
    });
    let after = crate::style::LANGUAGE_LOOKUPS.with(|count| count.get());
    assert_eq!(after, before);
    assert!(text_runs(paragraphs(&document.body)[0])
        .iter()
        .all(|run| run.lang.is_none()
            && run.lang_east_asia.is_none()
            && run.lang_bidi.is_none()
            && run.lang_script_class.is_none()));
    // A language attribute anywhere in the search order enables resolution.
    let tagged = r#"<style:style style:name="B" style:family="text"><style:text-properties style:country-asian="JP"/></style:style>"#;
    read_fixture(Fixture {
        automatic: tagged,
        body: r#"<text:p><text:span text:style-name="B">a</text:span></text:p>"#,
        ..Fixture::default()
    });
    assert!(crate::style::LANGUAGE_LOOKUPS.with(|count| count.get()) > after);
}

#[test]
fn untagged_items_build_no_cascade_for_their_own_class() {
    // Styles naming no language give every §20.358 class none, so a field,
    // ruby base or custom citation label after Han text is not classified:
    // it builds (and charges the work budget for) no cascade beyond those of
    // the same item after Latin text, whose class needs no lookup.
    let builds = |body: &str| {
        let before = crate::style::CASCADE_BUILDS.with(|count| count.get());
        let document = read_fixture(Fixture {
            body,
            ..Fixture::default()
        });
        let after = crate::style::CASCADE_BUILDS.with(|count| count.get());
        assert!(text_runs(paragraphs(&document.body)[0])
            .iter()
            .all(|run| run.lang_script_class.is_none()));
        after - before
    };
    let field =
        |lead: &str| format!("<text:p>{lead}<text:page-number>1</text:page-number></text:p>");
    assert_eq!(builds(&field("\u{6F22}")), builds(&field("a")));
    let ruby = |lead: &str, base: &str| {
        format!("<text:p>{lead}<text:ruby><text:ruby-base>{base}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby></text:p>")
    };
    assert_eq!(
        builds(&ruby("\u{6F22}", "\u{0434}")),
        builds(&ruby("\u{6F22}", "\u{6F22}"))
    );
    let note = |lead: &str, label: &str| {
        format!("<text:p>{lead}<text:note text:note-class=\"footnote\"><text:note-citation text:label=\"{label}\">{label}</text:note-citation><text:note-body><text:p>n</text:p></text:note-body></text:note></text:p>")
    };
    assert_eq!(
        builds(&note("\u{6F22}", "a")),
        builds(&note("\u{6F22}", "\u{6F22}"))
    );
    let numbered = |lead: &str| {
        format!("<text:p>{lead}<text:note text:note-class=\"footnote\"><text:note-citation>1</text:note-citation><text:note-body><text:p>n</text:p></text:note-body></text:note></text:p>")
    };
    assert_eq!(builds(&numbered("\u{6F22}")), builds(&numbered("a")));
}

#[test]
fn western_language_and_country_become_the_run_language() {
    let automatic = r#"<style:style style:name="Sr" style:family="text"><style:text-properties fo:language="sr" fo:country="rs"/></style:style><style:style style:name="Ro" style:family="text"><style:text-properties fo:language="ro"/></style:style><style:style style:name="None" style:family="text"><style:text-properties fo:language="none" fo:country="RS"/></style:style>"#;
    let document = read_fixture(Fixture {
        automatic,
        body: r#"<text:p><text:span text:style-name="Sr">а</text:span><text:span text:style-name="Ro">ș</text:span><text:span text:style-name="None">x</text:span>y</text:p>"#,
        ..Fixture::default()
    });
    let languages: Vec<Option<&str>> = text_runs(paragraphs(&document.body)[0])
        .iter()
        .map(|run| run.lang.as_deref())
        .collect();
    // BCP 47 language-region, the same tag the Asian/complex slots carry.
    // fo:language="none" names no language, like the unstyled "y".
    assert_eq!(languages, [Some("sr-RS"), Some("ro"), None, None]);
}

#[test]
fn fields_and_paragraph_marks_carry_the_run_language() {
    let automatic = r#"<style:style style:name="Sr" style:family="text"><style:text-properties fo:language="sr" fo:country="rs" style:language-asian="ja" style:country-asian="jp"/></style:style><style:style style:name="SrP" style:family="paragraph"><style:text-properties fo:language="sr" fo:country="rs" style:language-complex="ar" style:country-complex="sa"/></style:style>"#;
    let document = read_fixture(Fixture {
        automatic,
        body: r#"<text:p><text:span text:style-name="Sr"><text:page-number>1</text:page-number></text:span></text:p><text:p text:style-name="SrP"/>"#,
        ..Fixture::default()
    });
    let paragraphs = paragraphs(&document.body);
    let field = paragraphs[0]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Field(field) => Some(field),
            _ => None,
        })
        .expect("page-number field");
    // The page number is Latin-class text: its class's language is the
    // script-class fact; the axes keep the style's own values.
    assert_eq!(
        (
            field.lang_script_class.as_deref(),
            field.lang.as_deref(),
            field.lang_east_asia.as_deref()
        ),
        (Some("sr-RS"), Some("sr-RS"), Some("ja-JP"))
    );
    let mark = paragraphs[1]
        .paragraph_mark_font_facts
        .as_ref()
        .expect("paragraph mark facts");
    assert_eq!(
        (
            mark.lang_script_class.as_deref(),
            mark.lang.as_deref(),
            mark.lang_bidi.as_deref()
        ),
        (Some("sr-RS"), Some("sr-RS"), Some("ar-SA"))
    );
}

const THREE_LANGUAGES: &str = r#"<style:style style:name="T" style:family="text"><style:text-properties fo:language="fr" fo:country="FR" style:language-asian="zh" style:country-asian="CN" style:language-complex="ar" style:country-complex="SA"/></style:style>"#;

/// Each run's text, script-class language and three style axes.
type Languages<'a> = (String, Option<&'a str>, [Option<&'a str>; 3]);

fn languages(run: &TextRun) -> Languages<'_> {
    (
        run.text.clone(),
        run.lang_script_class.as_deref(),
        [
            run.lang.as_deref(),
            run.lang_east_asia.as_deref(),
            run.lang_bidi.as_deref(),
        ],
    )
}

#[test]
fn the_script_class_language_is_a_fact_beside_the_style_axes() {
    let document = read_fixture(Fixture {
        automatic: THREE_LANGUAGES,
        body: "<text:p><text:span text:style-name=\"T\">a\u{1D11E}\u{31C0}\u{5B57}\u{0627}</text:span>x</text:p>",
        ..Fixture::default()
    });
    let runs: Vec<_> = text_runs(paragraphs(&document.body)[0])
        .into_iter()
        .map(languages)
        .collect();
    // ODF Table 22: U+31C0 is Asian like U+5B57 and U+1D11E Latin, whatever
    // slot the renderer's §17.3.2.26 table gives them. The class language is
    // its own fact; every run keeps the style's three axes, so regional font
    // selection still reads the Asian setting. The unstyled "x" names no
    // language on any axis and carries no fact.
    let axes = [Some("fr-FR"), Some("zh-CN"), Some("ar-SA")];
    assert_eq!(
        runs,
        [
            ("a\u{1D11E}".to_string(), Some("fr-FR"), axes),
            ("\u{31C0}\u{5B57}".to_string(), Some("zh-CN"), axes),
            ("\u{0627}".to_string(), Some("ar-SA"), axes),
            ("x".to_string(), None, [None; 3]),
        ]
    );
}

#[test]
fn a_class_without_a_language_is_recorded_only_beside_another_class_language() {
    let automatic = r#"<style:style style:name="A" style:family="text"><style:text-properties style:language-asian="zh" style:country-asian="CN"/></style:style>"#;
    let document = read_fixture(Fixture {
        automatic,
        body: "<text:p><text:span text:style-name=\"A\">a\u{5B57}<text:page-number>1</text:page-number></text:span>b<text:page-number>2</text:page-number></text:p>",
        ..Fixture::default()
    });
    let items: Vec<(String, Option<&str>)> = paragraphs(&document.body)[0]
        .runs
        .iter()
        .filter_map(|run| match run {
            DocRun::Field(field) => {
                Some(("<page>".to_string(), field.lang_script_class.as_deref()))
            }
            DocRun::Text(text) => Some((text.text.clone(), text.lang_script_class.as_deref())),
            _ => None,
        })
        .collect();
    assert_eq!(
        items,
        [
            // Latin text of a style that names only an Asian language: the
            // empty fact keeps the renderer from using the Asian axis.
            ("a".to_string(), Some("")),
            ("\u{5B57}".to_string(), Some("zh-CN")),
            ("<page>".to_string(), Some("")),
            // No language on any axis: no fact, as in a document without
            // languages.
            ("b".to_string(), None),
            ("<page>".to_string(), None),
        ]
    );
}

#[test]
fn a_latin_class_character_keeps_the_asian_axis_for_regional_fonts() {
    // U+16FE2 is outside Table 22 and weak: it takes the Latin class of "a",
    // while the renderer's Unicode Han test may still select a regional face
    // for it from the Asian axis.
    let document = read_fixture(Fixture {
        automatic: THREE_LANGUAGES,
        body: "<text:p><text:span text:style-name=\"T\">a\u{16FE2}</text:span></text:p>",
        ..Fixture::default()
    });
    let runs: Vec<_> = text_runs(paragraphs(&document.body)[0])
        .into_iter()
        .map(languages)
        .collect();
    assert_eq!(
        runs,
        [(
            "a\u{16FE2}".to_string(),
            Some("fr-FR"),
            [Some("fr-FR"), Some("zh-CN"), Some("ar-SA")]
        )]
    );
}

#[test]
fn fields_and_ruby_bases_take_the_language_of_their_own_text() {
    let document = read_fixture(Fixture {
        automatic: THREE_LANGUAGES,
        body: "<text:p><text:span text:style-name=\"T\"><text:page-number>1</text:page-number>\u{5B57}<text:page-number>2</text:page-number><text:page-count>3</text:page-count><text:ruby><text:ruby-base>\u{0434}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby><text:ruby><text:ruby-base>\u{3001}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby><text:ruby><text:ruby-base>\u{2014}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby><text:ruby><text:ruby-base>a\u{5B57}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby></text:span></text:p>",
        ..Fixture::default()
    });
    let items: Vec<(String, Option<&str>)> = paragraphs(&document.body)[0]
        .runs
        .iter()
        .filter_map(|run| match run {
            DocRun::Field(field) => Some((
                format!("<{}>", field.field_type),
                field.lang_script_class.as_deref(),
            )),
            DocRun::Text(text) => Some((text.text.clone(), text.lang_script_class.as_deref())),
            _ => None,
        })
        .collect();
    assert_eq!(
        items,
        [
            // A page number or count is Latin text wherever it stands: at
            // the paragraph start and after Asian text alike.
            ("<page>".to_string(), Some("fr-FR")),
            ("\u{5B57}".to_string(), Some("zh-CN")),
            ("<page>".to_string(), Some("fr-FR")),
            ("<numPages>".to_string(), Some("fr-FR")),
            // A ruby base is classed by its own text: Cyrillic is Latin
            // class after U+5B57, U+3001 Asian.
            ("\u{0434}".to_string(), Some("fr-FR")),
            ("\u{3001}".to_string(), Some("zh-CN")),
            // A base of weak characters alone takes the preceding class.
            ("\u{2014}".to_string(), Some("zh-CN")),
            // A base of two classes is one run and names no one language.
            ("a\u{5B57}".to_string(), Some("")),
        ]
    );
}

#[test]
fn a_mixed_class_ruby_base_takes_a_language_its_classes_share() {
    // Latin and Asian classes naming one tag (ja-JP): the base `a字` keeps it.
    let same = r#"<style:style style:name="T" style:family="text"><style:text-properties fo:language="ja" fo:country="JP" style:language-asian="ja" style:country-asian="JP" style:language-complex="ar" style:country-complex="SA"/></style:style>"#;
    let base = |automatic: &'static str| {
        let document = read_fixture(Fixture {
            automatic,
            body: "<text:p><text:span text:style-name=\"T\"><text:ruby><text:ruby-base>a\u{5B57}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby></text:span></text:p>",
            ..Fixture::default()
        });
        let runs: Vec<(String, Option<String>, bool)> = text_runs(paragraphs(&document.body)[0])
            .iter()
            .map(|run| {
                (
                    run.text.clone(),
                    run.lang_script_class.clone(),
                    run.ruby.is_some(),
                )
            })
            .collect();
        runs
    };
    // One run, one annotation, the shared tag (the complex class, absent
    // from the base, does not take part).
    assert_eq!(
        base(same),
        [("a\u{5B57}".to_string(), Some("ja-JP".to_string()), true)]
    );
    // Classes naming different languages: no one language.
    assert_eq!(
        base(THREE_LANGUAGES),
        [("a\u{5B57}".to_string(), Some(String::new()), true)]
    );
}

#[test]
fn a_mixed_class_ruby_base_compares_tags_case_insensitively() {
    // BCP 47 tags are case-insensitive (RFC 5646 §2.1.1): `sl-rozaj` and
    // `SL-ROZAJ` name one language, which the base keeps (first spelling).
    let automatic = r#"<style:style style:name="T" style:family="text"><style:text-properties style:rfc-language-tag="sl-rozaj" style:rfc-language-tag-asian="SL-ROZAJ"/></style:style>"#;
    let document = read_fixture(Fixture {
        automatic,
        body: "<text:p><text:span text:style-name=\"T\"><text:ruby><text:ruby-base>a\u{5B57}</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby></text:span></text:p>",
        ..Fixture::default()
    });
    let runs: Vec<(String, Option<String>, bool)> = text_runs(paragraphs(&document.body)[0])
        .iter()
        .map(|run| {
            (
                run.text.clone(),
                run.lang_script_class.clone(),
                run.ruby.is_some(),
            )
        })
        .collect();
    assert_eq!(
        runs,
        [("a\u{5B57}".to_string(), Some("sl-rozaj".to_string()), true)]
    );
}

#[test]
fn custom_note_labels_take_the_language_of_their_own_text() {
    // Serbian Latin for the Latin class, Japanese for the Asian class, in
    // the body span and in the note paragraphs alike.
    let properties = r#"<style:text-properties fo:language="sr" fo:script="Latn" fo:country="RS" style:language-asian="ja" style:country-asian="JP"/>"#;
    let automatic = format!(
        r#"<style:style style:name="T" style:family="text">{properties}</style:style><style:style style:name="P" style:family="paragraph">{properties}</style:style>"#
    );
    let note = |label: &str| {
        format!("<text:note text:note-class=\"footnote\"><text:note-citation text:label=\"{label}\">{label}</text:note-citation><text:note-body><text:p text:style-name=\"P\">n</text:p></text:note-body></text:note>")
    };
    let body = format!(
        "<text:p><text:span text:style-name=\"T\">\u{5B57}{}{}</text:span></text:p>",
        note("\u{0434}"),
        note("\u{6CE8}")
    );
    let document = read_fixture(Fixture {
        automatic: &automatic,
        body: &body,
        ..Fixture::default()
    });
    let labelled = |runs: Vec<&TextRun>| -> Vec<(String, Option<String>)> {
        runs.iter()
            .filter(|run| run.note_ref.is_none() && !run.text.is_empty())
            .map(|run| (run.text.clone(), run.lang_script_class.clone()))
            .collect()
    };
    assert_eq!(
        labelled(text_runs(paragraphs(&document.body)[0])),
        [
            ("\u{5B57}".to_string(), Some("ja-JP".to_string())),
            // A Cyrillic label after U+5B57 is Latin-class text.
            ("\u{0434}".to_string(), Some("sr-Latn-RS".to_string())),
            ("\u{6CE8}".to_string(), Some("ja-JP".to_string())),
        ]
    );
    // The note story's copy of each label: an Asian label is Asian-class
    // text there too, whatever the Latin-class base properties.
    let story =
        |index: usize| labelled(text_runs(paragraphs(&document.footnotes[index].content)[0]));
    assert_eq!(
        story(0),
        [
            ("\u{0434}".to_string(), Some("sr-Latn-RS".to_string())),
            ("n".to_string(), Some("sr-Latn-RS".to_string())),
        ]
    );
    assert_eq!(
        story(1),
        [
            ("\u{6CE8}".to_string(), Some("ja-JP".to_string())),
            ("n".to_string(), Some("sr-Latn-RS".to_string())),
        ]
    );
    // The label keeps its run's font and size (only its language follows).
    let body_runs = text_runs(paragraphs(&document.body)[0]);
    let cyrillic = body_runs.iter().find(|run| run.text == "\u{0434}").unwrap();
    let han = body_runs.iter().find(|run| run.text == "\u{5B57}").unwrap();
    assert_eq!(
        (&cyrillic.font_family, cyrillic.font_size),
        (&han.font_family, han.font_size)
    );
}

#[test]
fn numbered_note_citations_take_the_language_of_their_own_text() {
    let note = |class: &str| {
        format!("<text:note text:note-class=\"{class}\"><text:note-citation>1</text:note-citation><text:note-body><text:p>n</text:p></text:note-body></text:note>")
    };
    let citations = |styles: &str| -> Vec<Option<String>> {
        let body = format!(
            "<text:p><text:span text:style-name=\"T\">{}\u{5B57}{}\u{0627}{}a{}</text:span></text:p>",
            note("footnote"),
            note("footnote"),
            note("endnote"),
            note("footnote"),
        );
        let document = read_fixture(Fixture {
            automatic: THREE_LANGUAGES,
            styles,
            body: &body,
            ..Fixture::default()
        });
        text_runs(paragraphs(&document.body)[0])
            .iter()
            .filter(|run| run.note_ref.is_some())
            .map(|run| run.lang_script_class.clone())
            .collect()
    };
    let latin = || Some("fr-FR".to_string());
    // A digit, letter or roman number is Latin text (§20.358 Table 22)
    // wherever it stands, as a page number is.
    assert_eq!(citations(""), [latin(), latin(), latin(), latin()]);
    // A circled number is in no class: that of the text before it.
    assert_eq!(
        citations(
            "<text:notes-configuration text:note-class=\"footnote\" style:num-format=\"\u{2460}, \u{2461}, \u{2462}, ...\"/>"
        ),
        [latin(), Some("zh-CN".to_string()), latin(), latin()]
    );
}

#[test]
fn class_language_tags_carry_script_and_rfc_language_tags() {
    let automatic = r#"<style:style style:name="S" style:family="text"><style:text-properties fo:language="sr" fo:script="latn" fo:country="rs" style:language-asian="zh" style:script-asian="Hant" style:country-asian="TW"/></style:style><style:style style:name="F" style:family="text"><style:text-properties fo:language="sl" fo:country="SI" style:rfc-language-tag="sl-rozaj"/></style:style><style:style style:name="N" style:family="text" style:parent-style-name="R"><style:text-properties fo:language="de" fo:country="DE"/></style:style>"#;
    // R is a common style: N, an automatic style, inherits from it.
    let styles = r#"<style:style style:name="R" style:family="text"><style:text-properties style:rfc-language-tag="sl-rozaj" style:rfc-language-tag-asian="ja-JP-u-ca-japanese" style:rfc-language-tag-complex="ar-SA-u-nu-arab"/></style:style>"#;
    let document = read_fixture(Fixture {
        automatic,
        styles,
        body: "<text:p><text:span text:style-name=\"S\">a\u{5B57}</text:span><text:span text:style-name=\"R\">b\u{5B57}\u{0627}</text:span><text:span text:style-name=\"F\">c</text:span><text:span text:style-name=\"N\">d\u{5B57}</text:span></text:p>",
        ..Fixture::default()
    });
    let runs: Vec<Languages<'_>> = text_runs(paragraphs(&document.body)[0])
        .into_iter()
        .map(languages)
        .collect();
    assert_eq!(
        runs,
        [
            // §20.222 / §20.356: the script subtag joins each class tag;
            // the regional axes keep language and country only.
            (
                "a".to_string(),
                Some("sr-Latn-RS"),
                [Some("sr-RS"), Some("zh-TW"), None]
            ),
            (
                "\u{5B57}".to_string(),
                Some("zh-Hant-TW"),
                [Some("sr-RS"), Some("zh-TW"), None]
            ),
            // §§20.343–20.345: an RFC 5646 tag alone names the class
            // language; it supplies no regional axis.
            ("b".to_string(), Some("sl-rozaj"), [None, None, None]),
            (
                "\u{5B57}".to_string(),
                Some("ja-JP-u-ca-japanese"),
                [None, None, None]
            ),
            (
                "\u{0627}".to_string(),
                Some("ar-SA-u-nu-arab"),
                [None, None, None]
            ),
            // A fallback language and country beside the RFC tag in one
            // style: the RFC tag is the language.
            (
                "c".to_string(),
                Some("sl-rozaj"),
                [Some("sl-SI"), None, None]
            ),
            // A language set nearer overrides an inherited RFC tag; the
            // Asian class keeps its inherited one.
            ("d".to_string(), Some("de-DE"), [Some("de-DE"), None, None]),
            (
                "\u{5B57}".to_string(),
                Some("ja-JP-u-ca-japanese"),
                [Some("de-DE"), None, None]
            ),
        ]
    );
}

#[test]
fn collapses_white_space_and_keeps_spaces_tabs_and_breaks() {
    let document = read_fixture(Fixture {
        body:
            "<text:p>\n  a \t b<text:s text:c=\"2\"/>cd<text:tab/>x<text:line-break/>  e  </text:p>",
        ..Fixture::default()
    });
    assert_eq!(
        texts(paragraphs(&document.body)[0]),
        ["a b  cd\tx", "<br>", " e"]
    );
    assert!((document.section.margin_left - 70.866).abs() < 0.01);
}

#[test]
fn adds_adjacent_margins_and_removes_them_between_contextual_paragraphs() {
    let styles = r##"<style:style style:name="A" style:family="paragraph"><style:paragraph-properties fo:margin-top="6pt" fo:margin-bottom="10pt"/></style:style><style:style style:name="C" style:family="paragraph"><style:paragraph-properties fo:margin-top="12pt" fo:margin-bottom="12pt" style:contextual-spacing="true"/></style:style>"##;
    let document = read_fixture(Fixture {
        styles,
        body: r##"<text:p text:style-name="A">a</text:p><text:p text:style-name="A">b</text:p><text:p text:style-name="C">c</text:p><text:p text:style-name="C">d</text:p>"##,
        ..Fixture::default()
    });
    let spacing: Vec<(f64, f64)> = paragraphs(&document.body)
        .iter()
        .map(|p| (p.space_before, p.space_after))
        .collect();
    assert_eq!(spacing, [(6.0, 0.0), (16.0, 0.0), (22.0, 0.0), (0.0, 0.0)]);
}

/// The settings.xml of a document LibreOffice wrote, with
/// AddParaTableSpacing `value` (no such item for `None`).
fn spacing_settings(value: Option<bool>) -> String {
    let item = value.map_or_else(String::new, |value| {
        format!(
            r##"<config:config-item config:name="AddParaTableSpacing" config:type="boolean">{value}</config:config-item>"##
        )
    });
    format!(
        r##"<office:document-settings {NS} xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><office:settings><config:config-item-set config:name="ooo:configuration-settings">{item}</config:config-item-set></office:settings></office:document-settings>"##
    )
}

/// LibreOffice adds two adjacent margins, or keeps the larger one of a
/// document whose settings say so (every import from Word): between
/// paragraphs, at tables, in cells, headers and frames alike.
#[test]
fn the_larger_of_two_margins_applies_without_add_para_table_spacing() {
    let styles = r##"<style:style style:name="A" style:family="paragraph"><style:paragraph-properties fo:margin-top="6pt" fo:margin-bottom="10pt"/></style:style><style:style style:name="B" style:family="paragraph"><style:paragraph-properties fo:margin-top="14pt" fo:margin-bottom="2pt"/></style:style>"##;
    let automatic = r##"<style:style style:name="T" style:family="table"><style:table-properties fo:margin-top="8pt" fo:margin-bottom="9pt"/></style:style>"##;
    let pair = r##"<text:p text:style-name="A">a</text:p><text:p text:style-name="B">b</text:p>"##;
    let body = format!(
        r##"{pair}<text:p text:style-name="A">c</text:p><table:table table:style-name="T"><table:table-column/><table:table-row><table:table-cell>{pair}</table:table-cell></table:table-row></table:table><text:p text:style-name="A">d</text:p>"##
    );
    let master = format!("<style:header>{pair}</style:header>");
    let read = |value: Option<Option<bool>>| {
        let settings = value.map(spacing_settings);
        let files: Vec<(&str, &[u8])> = settings
            .iter()
            .map(|text| ("settings.xml", text.as_bytes()))
            .collect();
        let document = read_fixture(Fixture {
            styles,
            automatic,
            master: &master,
            body: &body,
            files: &files,
            ..Fixture::default()
        });
        let spaces = |elements: &[BodyElement]| -> Vec<(f64, f64)> {
            paragraphs(elements)
                .iter()
                .map(|p| (p.space_before, p.space_after))
                .collect()
        };
        let cell = document
            .body
            .iter()
            .find_map(|element| match element {
                BodyElement::Table(table) => Some(&table.rows[0].cells[0]),
                _ => None,
            })
            .unwrap();
        let second = cell
            .content
            .iter()
            .filter_map(|element| match element {
                CellElement::Paragraph(p) => Some(p.space_before),
                _ => None,
            })
            .nth(1)
            .unwrap();
        let header = document.headers.default.as_ref().unwrap();
        (spaces(&document.body), second, spaces(&header.body)[1].0)
    };
    let sum = (
        vec![(6.0, 0.0), (24.0, 0.0), (8.0, 18.0), (15.0, 0.0)],
        24.0,
        24.0,
    );
    let larger = (
        vec![(6.0, 0.0), (14.0, 0.0), (6.0, 10.0), (9.0, 0.0)],
        14.0,
        14.0,
    );
    assert_eq!(read(Some(Some(false))), larger);
    assert_eq!(read(Some(Some(true))), sum);
    // LibreOffice adds them too when the item, or settings.xml, is missing.
    assert_eq!(read(Some(None)), sum);
    assert_eq!(read(None), sum);
}

/// The bottom margin of the last paragraph of a cell, a header or a footer
/// takes space only where the settings say so; a document without settings
/// keeps the cell's and drops the others' (LibreOffice's PDFs of each case).
#[test]
fn the_last_margin_of_a_cell_and_a_header_follow_their_settings() {
    let styles = r##"<style:style style:name="A" style:family="paragraph"><style:paragraph-properties fo:margin-bottom="10pt"/></style:style>"##;
    let body = r##"<table:table><table:table-column/><table:table-row><table:table-cell><text:p text:style-name="A">a</text:p><text:list><text:list-item><text:p text:style-name="A">b</text:p></text:list-item></text:list></table:table-cell></table:table-row></table:table>"##;
    let master = r##"<style:header><text:p text:style-name="A">h</text:p></style:header><style:footer><text:p text:style-name="A">f</text:p></style:footer>"##;
    let read = |items: Option<&str>| {
        let settings = items.map(|items| {
            let items: String = items
                .split_whitespace()
                .map(|name| format!(r##"<config:config-item config:name="{name}" config:type="boolean">true</config:config-item>"##))
                .collect();
            format!(r##"<office:document-settings {NS} xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0"><office:settings><config:config-item-set config:name="ooo:configuration-settings">{items}</config:config-item-set></office:settings></office:document-settings>"##)
        });
        let files: Vec<(&str, &[u8])> = settings
            .iter()
            .map(|text| ("settings.xml", text.as_bytes()))
            .collect();
        let document = read_fixture(Fixture {
            styles,
            master,
            body,
            files: &files,
            ..Fixture::default()
        });
        let Some(BodyElement::Table(table)) = document.body.first() else {
            panic!("a table");
        };
        let cell: Vec<f64> = table.rows[0].cells[0]
            .content
            .iter()
            .filter_map(|element| match element {
                CellElement::Paragraph(p) => Some(p.space_after),
                _ => None,
            })
            .collect();
        let end = |region: &HeadersFooters| {
            paragraphs(&region.default.as_ref().unwrap().body)[0].space_after
        };
        assert_eq!(end(&document.headers), end(&document.footers));
        (cell, end(&document.headers))
    };
    assert_eq!(read(None), (vec![0.0, 10.0], 0.0));
    assert_eq!(read(Some("")), (vec![0.0, 0.0], 0.0));
    assert_eq!(
        read(Some("AddParaSpacingToTableCells")),
        (vec![0.0, 10.0], 0.0)
    );
    assert_eq!(
        read(Some("HeaderSpacingBelowLastPara")),
        (vec![0.0, 0.0], 10.0)
    );
}

/// LibreOffice writes the four files of an embedded family into one face and
/// their weight and style on each file's URI.
#[test]
fn an_embedded_font_file_takes_the_style_on_its_uri() {
    // A second face list, beside the empty lists of automatic styles.
    let automatic = r##"</office:automatic-styles><office:font-face-decls><style:font-face style:name="F" svg:font-family="F"><svg:font-face-src><svg:font-face-uri xlink:href="Fonts/r.ttf" loext:font-style="normal" loext:font-weight="normal"/><svg:font-face-uri xlink:href="Fonts/b.ttf" loext:font-style="normal" loext:font-weight="bold"/><svg:font-face-uri xlink:href="Fonts/i.ttf" loext:font-style="italic" loext:font-weight="normal"/><svg:font-face-uri xlink:href="Fonts/z.ttf" loext:font-style="italic" loext:font-weight="bold"/></svg:font-face-src></style:font-face><style:font-face style:name="G" svg:font-family="G" svg:font-weight="bold"><svg:font-face-src><svg:font-face-uri xlink:href="Fonts/g.ttf"/></svg:font-face-src></style:font-face></office:font-face-decls><office:automatic-styles>"##;
    let document = read_fixture(Fixture {
        automatic,
        body: "<text:p>a</text:p>",
        files: &[
            ("Fonts/r.ttf", b"r"),
            ("Fonts/b.ttf", b"b"),
            ("Fonts/i.ttf", b"i"),
            ("Fonts/z.ttf", b"z"),
            ("Fonts/g.ttf", b"g"),
        ],
        ..Fixture::default()
    });
    let fonts: Vec<(&str, &str)> = document
        .embedded_fonts
        .iter()
        .map(|font| (font.part_path.as_str(), font.style.as_str()))
        .collect();
    assert_eq!(
        fonts,
        [
            ("Fonts/r.ttf", "regular"),
            ("Fonts/b.ttf", "bold"),
            ("Fonts/i.ttf", "italic"),
            ("Fonts/z.ttf", "boldItalic"),
            ("Fonts/g.ttf", "bold"),
        ]
    );
}

/// Contextual spacing on one of two paragraphs of a style: the first alone
/// drops its bottom margin; the second alone its top margin, where the
/// larger margin applies (LibreOffice's PDFs of both settings).
#[test]
fn contextual_spacing_on_one_paragraph_drops_its_own_margin() {
    let styles = r##"<style:style style:name="S" style:family="paragraph"/>"##;
    let automatic = r##"<style:style style:name="P" style:family="paragraph" style:parent-style-name="S"><style:paragraph-properties fo:margin-top="12pt" fo:margin-bottom="5pt"/></style:style><style:style style:name="C" style:family="paragraph" style:parent-style-name="S"><style:paragraph-properties fo:margin-top="10pt" fo:margin-bottom="20pt" style:contextual-spacing="true"/></style:style>"##;
    let body = r##"<text:p text:style-name="P">a</text:p><text:p text:style-name="C">b</text:p><text:p text:style-name="C">c</text:p><text:p text:style-name="P">d</text:p>"##;
    let read = |value: bool| {
        let settings = spacing_settings(Some(value));
        let document = read_fixture(Fixture {
            styles,
            automatic,
            body,
            files: &[("settings.xml", settings.as_bytes())],
            ..Fixture::default()
        });
        paragraphs(&document.body)
            .iter()
            .map(|p| p.space_before)
            .collect::<Vec<_>>()
    };
    assert_eq!(read(false), [12.0, 5.0, 0.0, 12.0]);
    assert_eq!(read(true), [12.0, 15.0, 0.0, 12.0]);
}

/// `loext:margin-gutter` is part of `fo:margin-left` already.
#[test]
fn a_gutter_does_not_widen_the_page_margin() {
    let document = read_fixture(Fixture {
        page: r##" loext:margin-gutter="10mm""##,
        body: "<text:p>x</text:p>",
        ..Fixture::default()
    });
    assert!((document.section.margin_left - 25.0 * 72.0 / 25.4).abs() < 1e-6);
}

/// A page break before a table starts a page, except where the table is the
/// document's first block.
#[test]
fn a_break_before_the_first_table_starts_no_page() {
    let automatic = r##"<style:style style:name="T" style:family="table"><style:table-properties fo:break-before="page"/></style:style>"##;
    let table = r##"<table:table table:style-name="T"><table:table-column/><table:table-row><table:table-cell><text:p>x</text:p></table:table-cell></table:table-row></table:table>"##;
    let breaks = |body: &str| {
        read_fixture(Fixture {
            automatic,
            body,
            ..Fixture::default()
        })
        .body
        .iter()
        .filter(|element| matches!(element, BodyElement::PageBreak { .. }))
        .count()
    };
    assert_eq!(breaks(&format!("{table}<text:p>a</text:p>")), 0);
    assert_eq!(breaks(&format!("<text:p>a</text:p>{table}")), 1);
}

#[test]
fn maps_line_heights_borders_and_padding() {
    let automatic = r##"<style:style style:name="F" style:family="paragraph"><style:paragraph-properties fo:line-height="20pt"/></style:style><style:style style:name="L" style:family="paragraph"><style:paragraph-properties style:line-height-at-least="30pt"/></style:style><style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:line-height="150%" fo:margin-left="10pt" fo:border="1pt solid #ff0000" fo:padding="2pt"/></style:style><style:style style:name="Q" style:family="paragraph"><style:paragraph-properties fo:padding-left="5pt"/></style:style>"##;
    let document = read_fixture(Fixture {
        automatic,
        body: r##"<text:p text:style-name="F">a</text:p><text:p text:style-name="L">b</text:p><text:p text:style-name="P">c</text:p><text:p text:style-name="Q">d</text:p>"##,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    let rule = |i: usize| {
        let spacing = p[i].line_spacing.as_ref().unwrap();
        (spacing.rule.as_str(), spacing.value)
    };
    assert_eq!(rule(0), ("exact", 20.0));
    assert_eq!(rule(1), ("atLeast", 30.0));
    assert_eq!(rule(2), ("auto", 1.5));
    // The border's outside sits at the margin; the text after the border and
    // its padding.
    assert_eq!(p[2].indent_left, 13.0);
    let borders = p[2].borders.as_ref().unwrap();
    // Equal borders of neighbours join without a line between them.
    assert!(borders.bottom.is_some() && borders.between.is_none());
    let left = borders.left.as_ref().unwrap();
    assert_eq!(
        (left.width, left.space, left.color.as_deref()),
        (1.0, 2.0, Some("ff0000"))
    );
    // Padding without a border insets the text.
    assert_eq!(p[3].indent_left, 5.0);
}

#[test]
fn resolves_character_properties() {
    let automatic = r##"<style:style style:name="T" style:family="text"><style:text-properties fo:letter-spacing="1pt" style:text-scale="50%" style:text-position="super 58%" fo:font-weight="bold" style:text-underline-style="dotted" style:text-underline-type="single" style:text-underline-width="auto" style:text-underline-color="font-color"/></style:style><style:style style:name="U" style:family="text"><style:text-properties fo:text-transform="uppercase" fo:font-variant="small-caps"/></style:style><style:style style:name="W" style:family="text"><style:text-properties fo:text-transform="lowercase" fo:font-size="150%"/></style:style><style:style style:name="H" style:family="text"><style:text-properties text:display="none"/></style:style>"##;
    let document = read_fixture(Fixture {
        automatic,
        body: r##"<text:p><text:span text:style-name="T">a</text:span><text:span text:style-name="U">b</text:span><text:span text:style-name="W">CD</text:span><text:span text:style-name="H">hidden</text:span></text:p>"##,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body)[0];
    let runs = text_runs(p);
    assert_eq!(runs.len(), 3);
    let a = runs[0];
    assert_eq!(a.char_spacing, Some(1.0));
    assert_eq!(a.char_scale, Some(0.5));
    assert!(a.bold);
    assert_eq!(a.underline_style.as_deref(), Some("dotted"));
    // Raised so the 58% glyphs' ascent ends at the full-size ascent.
    assert!((a.position.unwrap() - 0.8 * 0.42 * 12.0).abs() < 1e-9);
    assert!((a.font_size - 0.58 * 12.0).abs() < 1e-9);
    assert!(runs[1].all_caps && runs[1].small_caps);
    assert_eq!(runs[2].text, "cd");
    assert_eq!(runs[2].font_size, 18.0);
}

#[test]
fn splits_script_classes_into_their_own_faces() {
    let document = read_fixture(Fixture {
        body: "<text:p>Ab 日本 שלום</text:p>",
        ..Fixture::default()
    });
    let runs = text_runs(paragraphs(&document.body)[0]);
    let faces: Vec<(&str, Option<&str>, f64)> = runs
        .iter()
        .map(|r| (r.text.as_str(), r.font_family.as_deref(), r.font_size))
        .collect();
    assert_eq!(
        faces,
        [
            ("Ab ", Some("Liberation Serif"), 12.0),
            ("日本 ", Some("Hiragino Mincho ProN"), 10.5),
            ("שלום", Some("Liberation Serif"), 12.0),
        ]
    );
    assert_eq!((runs[2].cs, runs[2].rtl), (Some(true), None));
}

/// Marks and digits beside right-to-left text take the complex font in
/// LibreOffice, wherever its UAX #9 order puts them: the run keeps its own
/// class's font, has the complex font in its complex-script slot and names no
/// direction (the renderer orders the paragraph whole). A paragraph from left
/// to right without such text stays as it was.
#[test]
fn carries_the_complex_font_beside_right_to_left_text() {
    let automatic = r##"<style:style style:name="L" style:family="paragraph"><style:text-properties fo:font-size="12pt" style:font-size-complex="16pt" style:font-weight-complex="bold" style:font-name="Western" style:font-name-complex="Eastern"/></style:style><style:style style:name="R" style:family="paragraph" style:parent-style-name="L"><style:paragraph-properties style:writing-mode="rl-tb"/><style:text-properties fo:font-size="12pt" style:font-size-complex="16pt" style:font-weight-complex="bold" style:font-name="Western" style:font-name-complex="Eastern"/></style:style>"##;
    let body = r##"<text:p text:style-name="R">14 — שלום, (AB)<text:page-number>1</text:page-number></text:p><text:p text:style-name="L">Say שלום, go.</text:p><text:p text:style-name="R">12, 34.</text:p><text:p text:style-name="L">12, 34.</text:p><text:p text:style-name="L">שלום <text:page-number>5</text:page-number></text:p>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let slots: Vec<Vec<(String, f64, f64, bool)>> = paragraphs(&document.body)
        .iter()
        .map(|paragraph| {
            assert!(text_runs(paragraph).iter().all(|run| run.rtl.is_none()));
            paragraph
                .runs
                .iter()
                .map(|run| match run {
                    DocRun::Text(run) => (
                        run.text.clone(),
                        run.font_size,
                        run.font_size_cs.unwrap(),
                        run.bold_cs.unwrap(),
                    ),
                    DocRun::Field(run) => (
                        run.fallback_text.clone(),
                        run.font_size,
                        run.font_size_cs.unwrap(),
                        run.bold_cs.unwrap(),
                    ),
                    _ => panic!("text and fields only"),
                })
                .collect()
        })
        .collect();
    let run = |text: &str, size, complex, bold| (text.to_string(), size, complex, bold);
    assert_eq!(
        slots,
        [
            vec![
                run("14 — ", 12.0, 16.0, true),
                run("שלום", 16.0, 16.0, true),
                run(", (AB)", 12.0, 16.0, true),
                run("1", 12.0, 16.0, true),
            ],
            vec![
                run("Say ", 12.0, 16.0, true),
                run("שלום", 16.0, 16.0, true),
                run(", go.", 12.0, 16.0, true),
            ],
            vec![run("12, 34.", 12.0, 16.0, true)],
            vec![run("12, 34.", 12.0, 12.0, false)],
            // A page number has both fonts too, whatever stands before it.
            vec![run("שלום ", 16.0, 16.0, true), run("5", 12.0, 16.0, true),],
        ]
    );
}

/// So do a list label and the number of a note in right-to-left text.
#[test]
fn a_label_in_right_to_left_text_carries_the_complex_font() {
    let automatic = r##"<style:style style:name="R" style:family="paragraph"><style:paragraph-properties style:writing-mode="rl-tb"/><style:text-properties fo:font-size="12pt" style:font-size-complex="16pt"/></style:style><text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style>"##;
    let body = r##"<text:list text:style-name="N"><text:list-item><text:p text:style-name="R">א<text:note text:id="n" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p text:style-name="R">ב</text:p></text:note-body></text:note></text:p></text:list-item></text:list>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let label = text_runs(paragraphs(&document.body)[0])[0];
    assert!(label.list_label.is_some());
    assert_eq!((label.font_size, label.font_size_cs), (12.0, Some(16.0)));
    let number = text_runs(paragraphs(&document.footnotes[0].content)[0])[0];
    assert!(number.note_ref.is_some());
    assert_eq!(number.font_size_cs, Some(16.0));
}

/// LibreOffice orders a text field as one neutral character: in a paragraph
/// with right-to-left text its value is a marked run of its own, elsewhere it
/// joins the text around it.
#[test]
fn marks_the_value_of_a_field_in_right_to_left_text() {
    let automatic = r##"<style:style style:name="R" style:family="paragraph"><style:paragraph-properties style:writing-mode="rl-tb"/></style:style>"##;
    let text = r##"MOJ <text:date>2026</text:date><text:meta> x</text:meta>"##;
    let body = format!(
        r##"<text:p text:style-name="R">{text}</text:p><text:p>{text}</text:p><text:p>א <text:date>2026</text:date></text:p>"##
    );
    let document = read_fixture(Fixture {
        automatic,
        body: &body,
        ..Fixture::default()
    });
    let values: Vec<Vec<(&str, bool)>> = paragraphs(&document.body)
        .iter()
        .map(|paragraph| {
            text_runs(paragraph)
                .iter()
                .map(|run| (run.text.as_str(), run.field_value))
                .collect()
        })
        .collect();
    assert_eq!(values[0], [("MOJ ", false), ("2026", true), (" x", false)]);
    assert_eq!(values[1], [("MOJ 2026 x", false)]);
    assert_eq!(values[2].last(), Some(&("2026", true)));
}

/// A list paragraph that shows nothing and whose mark is hidden has no label;
/// the list counts it (LibreOffice).
#[test]
fn a_hidden_empty_list_paragraph_has_no_label() {
    let automatic = r##"<style:style style:name="H" style:family="text"><style:text-properties text:display="none"/></style:style><text:list-style style:name="N"><text:list-level-style-number text:level="1" style:num-format="1" style:num-suffix="."/></text:list-style>"##;
    let item = |attributes: &str, text: &str| {
        format!("<text:list-item><text:p{attributes}>{text}</text:p></text:list-item>")
    };
    let hidden = r##" loext:marker-style-name="H""##;
    let body = format!(
        r##"<text:list text:style-name="N">{}{}{}{}{}</text:list>"##,
        item(hidden, ""),
        item(hidden, r##"<text:bookmark text:name="b"/>"##),
        item(hidden, "a"),
        item("", ""),
        item("", "b")
    );
    let document = read_fixture(Fixture {
        automatic,
        body: &body,
        ..Fixture::default()
    });
    let labels: Vec<Option<&str>> = paragraphs(&document.body)
        .iter()
        .map(|paragraph| {
            text_runs(paragraph)
                .first()
                .filter(|run| run.list_label.is_some())
                .map(|run| run.text.as_str())
        })
        .collect();
    assert_eq!(labels, [None, None, Some("3."), Some("4."), Some("5.")]);
}

#[test]
fn maps_tables_with_spans_and_covered_cells() {
    let automatic = r##"<style:style style:name="Tb" style:family="table"><style:table-properties style:width="200pt" table:align="left"/></style:style><style:style style:name="Cl" style:family="table-column"><style:table-column-properties style:column-width="100pt"/></style:style><style:style style:name="Cell" style:family="table-cell"><style:table-cell-properties fo:border="0.5pt solid #000000" fo:padding="2pt" fo:background-color="#00ff00" style:vertical-align="middle"/></style:style><style:style style:name="R" style:family="table-row"><style:table-row-properties style:min-row-height="30pt"/></style:style>"##;
    let body = r##"<table:table table:style-name="Tb"><table:table-column table:style-name="Cl" table:number-columns-repeated="2"/><table:table-header-rows><table:table-row table:style-name="R"><table:table-cell table:style-name="Cell" table:number-columns-spanned="2"><text:p>head</text:p></table:table-cell><table:covered-table-cell/></table:table-row></table:table-header-rows><table:table-row><table:table-cell table:number-rows-spanned="2"><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row><table:table-row><table:covered-table-cell/><table:table-cell><text:p>c</text:p></table:table-cell></table:table-row></table:table><text:p>after</text:p>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let BodyElement::Table(table) = &document.body[0] else {
        panic!("a table")
    };
    let table: &DocTable = table;
    assert_eq!(table.col_widths, [100.0, 100.0]);
    assert_eq!(table.rows.len(), 3);
    let head = &table.rows[0];
    assert!(head.is_header);
    assert_eq!(
        (head.row_height, head.row_height_rule.as_str()),
        (Some(30.0), "atLeast")
    );
    assert_eq!(head.cells.len(), 1);
    assert_eq!(head.cells[0].col_span, 2);
    assert_eq!(head.cells[0].background.as_deref(), Some("00ff00"));
    assert_eq!(head.cells[0].v_align, "center");
    assert_eq!(table.rows[1].cells[0].v_merge, Some(true));
    assert_eq!(table.rows[2].cells[0].v_merge, Some(false));
    assert_eq!(table.rows[2].cells.len(), 2);
    let CellElement::Paragraph(c) = &table.rows[2].cells[1].content[0] else {
        panic!()
    };
    assert_eq!(texts(c), ["c"]);
}

/// The first page of a page style has its own regions, not the pages on which
/// its text sections start.
#[test]
fn a_text_section_starts_no_first_page() {
    let columns = r##"<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2"/></style:section-properties></style:style>"##;
    let document = read_fixture(Fixture {
        automatic: columns,
        master: r##"<style:footer><text:p>f</text:p></style:footer><style:footer-first><text:p>1</text:p></style:footer-first>"##,
        body: r##"<text:p>a</text:p><text:section text:style-name="S" text:name="s"><text:p>b</text:p></text:section><text:p>c</text:p>"##,
        ..Fixture::default()
    });
    let breaks: Vec<bool> = document
        .body
        .iter()
        .filter_map(|element| match element {
            BodyElement::SectionBreak { title_page, .. } => Some(*title_page),
            _ => None,
        })
        .collect();
    assert_eq!(breaks, [true, false]);
    assert!(!document.section.title_page);
}

#[test]
fn page_headers_footers_and_first_page_regions() {
    let page_children = r##"<style:header-style><style:header-footer-properties fo:min-height="10pt" fo:margin-bottom="5pt"/></style:header-style><style:footer-style><style:header-footer-properties fo:min-height="8pt" fo:margin-top="4pt"/></style:footer-style>"##;
    let master = r##"<style:header><text:p>Head <text:page-number>1</text:page-number> of <text:page-count>2</text:page-count></text:p></style:header><style:header-first><text:p>First</text:p></style:header-first><style:footer><text:p>Foot</text:p></style:footer>"##;
    let document = read_fixture(Fixture {
        page_children,
        master,
        ..Fixture::default()
    });
    let mm = 72.0 / 25.4;
    assert!((document.section.header_distance - 20.0 * mm).abs() < 1e-6);
    assert!((document.section.margin_top - (20.0 * mm + 10.0)).abs() < 1e-6);
    assert!((document.section.margin_bottom - (20.0 * mm + 8.0)).abs() < 1e-6);
    assert!(document.section.title_page);
    let header = document.headers.default.as_ref().unwrap();
    assert_eq!(
        texts(paragraphs(&header.body)[0]),
        ["Head ", "<page>", " of ", "<numPages>"]
    );
    let first = document.headers.first.as_ref().unwrap();
    assert_eq!(texts(paragraphs(&first.body)[0]), ["First"]);
    // The footer has no first-page variant: its ordinary story.
    let footer_first = document.footers.first.as_ref().unwrap();
    assert_eq!(texts(paragraphs(&footer_first.body)[0]), ["Foot"]);
}

#[test]
fn page_style_changes_and_column_sections_become_docx_sections() {
    let styles_automatic = r##"<style:page-layout style:name="pm2"><style:page-layout-properties fo:page-width="297mm" fo:page-height="210mm" fo:margin-top="10mm" fo:margin-bottom="10mm" fo:margin-left="10mm" fo:margin-right="10mm" style:num-format="i"/></style:page-layout>"##;
    let masters = r##"<style:master-page style:name="Wide" style:page-layout-name="pm2"/>"##;
    let automatic = r##"<style:style style:name="PW" style:family="paragraph" style:master-page-name="Wide"><style:paragraph-properties style:page-number="5"/></style:style><style:style style:name="S2" style:family="section"><style:section-properties><style:columns fo:column-count="2" fo:column-gap="12pt"/></style:section-properties></style:style>"##;
    let body = r##"<text:p>one</text:p><text:section text:name="s" text:style-name="S2"><text:p>two</text:p></text:section><text:p>three</text:p><text:p text:style-name="PW">four</text:p>"##;
    let document = read_fixture(Fixture {
        styles_automatic,
        masters,
        automatic,
        body,
        ..Fixture::default()
    });
    let outline: Vec<String> = document
        .body
        .iter()
        .map(|element| match element {
            BodyElement::Paragraph(p) => texts(p).join(""),
            BodyElement::SectionBreak { kind, columns, .. } => {
                format!("§{kind}:{}", columns.as_ref().map_or(1, |c| c.count))
            }
            _ => "?".into(),
        })
        .collect();
    assert_eq!(
        outline,
        [
            "one",
            "§nextPage:1",
            "two",
            "§continuous:2",
            "three",
            "§continuous:1",
            "four"
        ]
    );
    let section = &document.section;
    assert!(document.settings.as_ref().unwrap().physical_section_parity);
    assert_eq!(section.section_start.as_deref(), Some("nextPage"));
    assert!((section.page_width - 297.0 * 72.0 / 25.4).abs() < 1e-6);
    let numbering = section.page_num_type.as_ref().unwrap();
    assert_eq!(
        (numbering.start, numbering.fmt.as_deref()),
        (Some(5), Some("lowerRoman"))
    );
}

#[test]
fn notes_become_docx_notes_with_their_marks() {
    let document = read_fixture(Fixture {
        body: r##"<text:p>Text<text:note text:id="ftn1" text:note-class="footnote"><text:note-citation>1</text:note-citation><text:note-body><text:p>Note text</text:p></text:note-body></text:note>, more<text:note text:note-class="endnote"><text:note-citation text:label="*">*</text:note-citation><text:note-body><text:p>End</text:p></text:note-body></text:note></text:p>"##,
        ..Fixture::default()
    });
    let runs = text_runs(paragraphs(&document.body)[0]);
    let reference = runs.iter().find(|r| r.note_ref.is_some()).unwrap();
    let note_ref = reference.note_ref.as_ref().unwrap();
    assert_eq!(
        (note_ref.kind.as_str(), note_ref.id.as_str()),
        ("footnote", "1")
    );
    assert_eq!(document.footnotes.len(), 1);
    assert_eq!(document.endnotes.len(), 1);
    let note = paragraphs(&document.footnotes[0].content)[0];
    // The note's own number placeholder, then its text.
    let note_runs = text_runs(note);
    assert!(note_runs[0]
        .note_ref
        .as_ref()
        .is_some_and(|r| r.id.is_empty()));
    assert_eq!(note_runs.last().unwrap().text, "Note text");
    let custom = runs
        .iter()
        .filter(|r| r.note_ref.as_ref().is_some_and(|n| n.kind == "endnote"))
        .collect::<Vec<_>>();
    assert!(custom[0].note_ref.as_ref().unwrap().custom_mark_follows);
}

#[test]
fn frames_become_anchored_pictures_and_text_boxes() {
    let png = image::tests_png();
    let styles = r##"<style:style style:name="Graphics" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="center" style:horizontal-rel="paragraph" style:vertical-pos="from-top" style:vertical-rel="paragraph"/></style:style>"##;
    let automatic = r##"<style:style style:name="fr1" style:family="graphic" style:parent-style-name="Graphics"/><style:style style:name="fr2" style:family="graphic"><style:graphic-properties fo:background-color="#ffff00" fo:padding="3pt" fo:border="1pt solid #0000ff" style:wrap="none"/></style:style>"##;
    let body = r##"<text:p>before<draw:frame draw:style-name="fr1" text:anchor-type="paragraph" svg:y="12pt" svg:width="72pt" svg:height="36pt" draw:z-index="2"><draw:image xlink:href="Pictures/a.png"/></draw:frame><draw:frame text:anchor-type="as-char" svg:width="10pt" svg:height="10pt"><draw:image xlink:href="Pictures/a.png"/></draw:frame><draw:frame draw:style-name="fr2" text:anchor-type="char" svg:x="5pt" svg:y="6pt" svg:width="100pt" fo:min-height="20pt"><draw:text-box><text:p>boxed</text:p></draw:text-box></draw:frame></text:p>"##;
    let (document, resources) = read_fixture_resources(Fixture {
        styles,
        automatic,
        body,
        files: &[("Pictures/a.png", &png)],
        ..Fixture::default()
    });
    assert_eq!(resources.len(), 1);
    assert_eq!(resources[0].mime_type, "image/png");
    let p = paragraphs(&document.body)[0];
    assert_eq!(
        texts(p),
        ["before", "<host>", "<image>", "<image>", "<host>", "<shape>"]
    );
    let DocRun::Image(floating) = &p.runs[2] else {
        panic!()
    };
    assert!(floating.anchor);
    assert_eq!(floating.anchor_x_align.as_deref(), Some("center"));
    assert_eq!(floating.anchor_y_pt, 12.0);
    assert_eq!(floating.wrap_mode.as_deref(), Some("square"));
    let DocRun::Image(inline) = &p.runs[3] else {
        panic!()
    };
    assert!(!inline.anchor);
    let DocRun::Shape(shape) = &p.runs[5] else {
        panic!()
    };
    assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (5.0, 6.0));
    // LibreOffice draws the corners of a border square.
    assert_eq!(shape.stroke_join.as_deref(), Some("miter"));
    assert_eq!(shape.wrap_mode.as_deref(), Some("topAndBottom"));
    assert_eq!(shape.text_inset_l, 4.0);
    assert_eq!(shape.text_autofit.as_deref(), Some("sp"));
    let TextBoxBlockWire::Body(BodyElement::Paragraph(boxed)) = &shape.text_box_content[0] else {
        panic!()
    };
    assert_eq!(texts(boxed), ["boxed"]);
}

#[test]
fn numbers_lists_and_headings() {
    let styles = r##"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-suffix="." style:num-format="1"><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="listtab" text:list-tab-stop-position="36pt" fo:text-indent="-18pt" fo:margin-left="36pt"/></style:list-level-properties></text:list-level-style-number><text:list-level-style-number text:level="2" style:num-format="a" style:num-suffix=")" text:display-levels="2"><style:list-level-properties text:space-before="36pt" text:min-label-width="18pt"/></text:list-level-style-number></text:list-style><text:outline-style style:name="Outline"><text:outline-level-style text:level="1" style:num-format="I" style:num-suffix=" "><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="nothing"/></style:list-level-properties></text:outline-level-style></text:outline-style>"##;
    let body = r##"<text:h text:outline-level="1">Intro</text:h><text:list text:style-name="L"><text:list-item><text:p>one</text:p><text:list><text:list-item><text:p>sub</text:p></text:list-item></text:list></text:list-item><text:list-item><text:p>two</text:p></text:list-item></text:list><text:h text:outline-level="1">Next</text:h>"##;
    let document = read_fixture(Fixture {
        styles,
        body,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    let labels: Vec<Vec<String>> = p.iter().map(|p| texts(p)).collect();
    assert_eq!(labels[0], ["I ", "Intro"]);
    assert_eq!(labels[1], ["1.", "\t", "one"]);
    assert_eq!(labels[2], ["1.a)", "\t", "sub"]);
    assert_eq!(labels[3], ["2.", "\t", "two"]);
    assert_eq!(labels[4], ["II ", "Next"]);
    assert_eq!((p[1].indent_left, p[1].indent_first), (36.0, -18.0));
    // The label width and position mode: the text at space-before plus the
    // minimum label width, the label hanging before it.
    assert_eq!((p[2].indent_left, p[2].indent_first), (54.0, -18.0));
    assert_eq!(p[1].tab_stops[0].pos, 36.0);
}

#[test]
fn list_levels_outside_one_to_ten_are_ignored() {
    // Levels 0, 11 and a non-number are not ODF list levels: their
    // definitions are skipped, the defined ones still number the list.
    let styles = r##"<text:list-style style:name="L"><text:list-level-style-number text:level="0" style:num-format="I"/><text:list-level-style-number text:level="1" style:num-suffix="." style:num-format="1"><style:text-properties fo:font-weight="bold"/></text:list-level-style-number><text:list-level-style-number text:level="11" style:num-format="A"><style:text-properties fo:font-style="italic"/></text:list-level-style-number><text:list-level-style-bullet text:level="x" text:bullet-char="*"/></text:list-style>"##;
    let body = r##"<text:list text:style-name="L"><text:list-item><text:p>one</text:p></text:list-item><text:list-item><text:p>two</text:p></text:list-item></text:list><text:numbered-paragraph text:list-id="n" text:style-name="L" text:level="12"><text:p>deep</text:p></text:numbered-paragraph>"##;
    let document = read_fixture(Fixture {
        styles,
        body,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    assert_eq!(texts(p[0])[0], "1.");
    assert_eq!(texts(p[1])[0], "2.");
    assert_eq!(texts(p[2]).last().map(String::as_str), Some("deep"));

    // A style whose only definition is level 0 defines no level: its
    // "I." format is not borrowed as the nearest lower level.
    let styles = r##"<text:list-style style:name="Z"><text:list-level-style-number text:level="0" style:num-suffix="." style:num-format="I"/></text:list-style>"##;
    let body = r##"<text:list text:style-name="Z"><text:list-item><text:p>zero</text:p></text:list-item></text:list>"##;
    let document = read_fixture(Fixture {
        styles,
        body,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    assert!(
        texts(p[0]).iter().all(|text| text != "I."),
        "{:?}",
        texts(p[0])
    );
    assert_eq!(texts(p[0]).last().map(String::as_str), Some("zero"));
}

#[test]
fn repeated_and_unreferenceable_styles_do_not_refuse_the_document() {
    // A repeated name in one family: the later definition is used. Styles
    // without a name or family, a default style without a family and a
    // nameless list style are skipped.
    let styles = r##"<style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:margin-left="10pt"/></style:style><style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:margin-left="20pt"/></style:style><style:style style:family="paragraph"/><style:style style:name="Q"/><style:default-style><style:text-properties fo:font-size="30pt"/></style:default-style><text:list-style><text:list-level-style-bullet text:level="1" text:bullet-char="*"/></text:list-style><text:list-style style:name="L"/><text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-suffix=")" style:num-format="a"/></text:list-style>"##;
    let automatic = r##"<style:style style:name="A" style:family="paragraph" style:parent-style-name="P"><style:paragraph-properties fo:margin-right="5pt"/></style:style><style:style style:name="A" style:family="paragraph" style:parent-style-name="P"><style:paragraph-properties fo:margin-right="7pt"/></style:style><style:style style:family="text"/>"##;
    let body = r##"<text:p text:style-name="P">common</text:p><text:p text:style-name="A">automatic</text:p><text:list text:style-name="L"><text:list-item><text:p>item</text:p></text:list-item></text:list>"##;
    let document = read_fixture(Fixture {
        styles,
        automatic,
        body,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    assert_eq!(p[0].indent_left, 20.0);
    assert_eq!((p[1].indent_left, p[1].indent_right), (20.0, 7.0));
    assert_eq!(texts(p[2])[0], "a)");
}

#[test]
fn hyperlinks_tracked_deletions_and_fields() {
    let body = r##"<text:tracked-changes><text:changed-region text:id="c1"><text:deletion><office:change-info/><text:p>gone</text:p></text:deletion></text:changed-region></text:tracked-changes><text:p><text:a xlink:href="https://example.com/">link</text:a> <text:a xlink:href="#mark">inner</text:a><text:change-start text:change-id="c1"/>dropped<text:change-end text:change-id="c1"/> <text:date>2026-01-01</text:date><text:bookmark text:name="mark"/></text:p>"##;
    let document = read_fixture(Fixture {
        body,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body)[0];
    let runs = text_runs(p);
    assert_eq!(runs[0].hyperlink.as_deref(), Some("https://example.com/"));
    assert_eq!(runs[2].hyperlink_anchor.as_deref(), Some("mark"));
    let all: String = runs.iter().map(|r| r.text.as_str()).collect();
    assert_eq!(all, "link inner 2026-01-01");
    assert_eq!(p.bookmarks, ["mark"]);
}

#[test]
fn custom_shapes_evaluate_their_geometry() {
    let automatic = r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:fill="solid" draw:fill-color="#ff0000" draw:stroke="none" style:wrap="run-through" style:run-through="background"/></style:style>"##;
    let body = r##"<text:p><draw:custom-shape draw:style-name="gr1" text:anchor-type="paragraph" svg:x="1pt" svg:y="2pt" svg:width="50pt" svg:height="50pt"><draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:type="isosceles-triangle" draw:modifiers="10800" draw:enhanced-path="M $0 0 L 21600 21600 0 21600 Z N"/></draw:custom-shape>x</text:p>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body)[0];
    let shape = p
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .unwrap();
    assert!(shape.behind_doc);
    assert_eq!(shape.stroke, None);
    assert!(
        matches!(&shape.fill, Some(docx_model::ShapeFill::Solid { color }) if color == "ff0000")
    );
    assert_eq!(shape.subpaths.len(), 1);
    assert!(
        matches!(shape.subpaths[0][0], docx_model::PathCmd::MoveTo { x, y } if x == 0.5 && y == 0.0)
    );
}

/// The points of a custom shape's sub-paths, 100 pt wide and 50 pt high,
/// as shares of its box.
fn custom_shape_points(geometry: &str) -> Vec<Vec<(f64, f64)>> {
    let body = format!(
        r##"<text:p><draw:custom-shape xmlns:drawooo="http://openoffice.org/2010/draw" text:anchor-type="paragraph" svg:width="100pt" svg:height="50pt">{geometry}</draw:custom-shape>x</text:p>"##
    );
    let document = read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    });
    let shape = only_shape(&document);
    shape_points(shape)
}

fn only_shape(document: &docx_model::Document) -> &docx_model::ShapeRun {
    paragraphs(&document.body)[0]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape.as_ref()),
            _ => None,
        })
        .expect("a shape")
}

fn shape_points(shape: &docx_model::ShapeRun) -> Vec<Vec<(f64, f64)>> {
    let round = |v: f64| (v * 1000.0).round() / 1000.0;
    shape
        .subpaths
        .iter()
        .map(|path| {
            path.iter()
                .filter_map(|command| match command {
                    docx_model::PathCmd::MoveTo { x, y }
                    | docx_model::PathCmd::LineTo { x, y }
                    | docx_model::PathCmd::CubicBezTo { x, y, .. } => Some((round(*x), round(*y))),
                    _ => None,
                })
                .collect()
        })
        .collect()
}

#[test]
fn an_empty_view_box_leaves_the_path_in_the_shapes_own_size() {
    // LibreOffice writes `svg:viewBox="0 0 0 0"` for the DrawingML
    // shapes of a Word document: the path is in the shape's own size, which its equations
    // call logwidth and logheight.
    assert_eq!(
        custom_shape_points(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 0 0" draw:type="ooxml-rect" draw:enhanced-path="M 0 0 L ?f3 0 ?f3 ?f2 0 ?f2 Z N"><draw:equation draw:name="f2" draw:formula="logheight"/><draw:equation draw:name="f3" draw:formula="logwidth"/></draw:enhanced-geometry>"##
        ),
        [[(0.0, 0.0), (1.0, 0.0), (1.0, 1.0), (0.0, 1.0)]]
    );
    // One empty axis only: the other keeps the view box.
    assert_eq!(
        custom_shape_points(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 200 0" draw:enhanced-path="M 0 0 L 100 ?f0 N"><draw:equation draw:name="f0" draw:formula="logheight/2"/></draw:enhanced-geometry>"##
        ),
        [[(0.0, 0.0), (0.5, 0.5)]]
    );
    // Without the attribute the path is in 21600 units.
    assert_eq!(
        custom_shape_points(
            r##"<draw:enhanced-geometry draw:enhanced-path="M 0 0 L 10800 21600 N"/>"##
        ),
        [[(0.0, 0.0), (0.5, 1.0)]]
    );
}

#[test]
fn sub_view_sizes_give_each_path_its_units() {
    let two = "M 0 0 L 100 50 N M 0 0 L 100 50 N";
    // Each path set (up to its N) has its own pair, whatever the view box.
    for view in ["0 0 0 0", "0 0 21600 21600"] {
        assert_eq!(
            custom_shape_points(&format!(
                r##"<draw:enhanced-geometry svg:viewBox="{view}" draw:type="ooxml-non-primitive" drawooo:sub-view-size="100 50 200 100" draw:enhanced-path="{two}"/>"##
            )),
            [[(0.0, 0.0), (1.0, 1.0)], [(0.0, 0.0), (0.5, 0.5)]],
            "{view}"
        );
    }
    // A path past the pairs is in the view box's units again.
    assert_eq!(
        custom_shape_points(&format!(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 400 400" drawooo:sub-view-size="100 50" draw:enhanced-path="{two}"/>"##
        )),
        [[(0.0, 0.0), (1.0, 1.0)], [(0.0, 0.0), (0.25, 0.125)]]
    );
    // A line has no extent on one axis; the other keeps its scale.
    assert_eq!(
        custom_shape_points(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 0 0" drawooo:sub-view-size="100 0" draw:enhanced-path="M 0 0 L 100 0 N"/>"##
        ),
        [[(0.0, 0.0), (1.0, 0.0)]]
    );
    // `width` and its companions are the size of the path being read.
    assert_eq!(
        custom_shape_points(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 0 0" drawooo:sub-view-size="100 50 200 100" draw:enhanced-path="M 0 0 L ?w ?b N M 0 0 L ?w ?b N"><draw:equation draw:name="w" draw:formula="width"/><draw:equation draw:name="b" draw:formula="bottom/2"/></draw:enhanced-geometry>"##
        ),
        [[(0.0, 0.0), (1.0, 0.5)], [(0.0, 0.0), (1.0, 0.5)]]
    );
}

#[test]
fn the_extended_path_replaces_the_one_without_its_arcs() {
    // LibreOffice writes a path with arc commands twice: the ODF attribute
    // without the arcs, the whole path in its own namespace.
    let points = custom_shape_points(
        r##"<draw:enhanced-geometry svg:viewBox="0 0 0 0" draw:type="ooxml-ellipse" draw:enhanced-path="M 0 ?h Z N" drawooo:enhanced-path="M 0 ?h G ?w ?h 180 360 Z N"><draw:equation draw:name="w" draw:formula="logwidth/2"/><draw:equation draw:name="h" draw:formula="logheight/2"/></draw:enhanced-geometry>"##,
    );
    assert_eq!(
        points,
        [[
            (0.0, 0.5),
            (0.0, 0.5),
            (0.5, 0.0),
            (1.0, 0.5),
            (0.5, 1.0),
            (0.0, 0.5)
        ]]
    );
}

#[test]
fn flat_freeform_lines_keep_the_scale_of_their_length() {
    // LibreOffice writes a level polyline or path with `svg:viewBox="0 0
    // 8000 0"`: no extent on one axis is not a missing view box.
    for line in [
        r##"<draw:polyline svg:width="100pt" svg:height="0pt" svg:viewBox="0 0 8000 0" draw:points="0,0 2000,0 8000,0"/>"##,
        r##"<draw:path svg:width="100pt" svg:height="0pt" svg:viewBox="0 0 8000 0" svg:d="M0 0h2000l6000 0"/>"##,
    ] {
        let document = read_fixture(Fixture {
            body: &format!("<text:p>{line}x</text:p>"),
            ..Fixture::default()
        });
        assert_eq!(
            shape_points(only_shape(&document)),
            [[(0.0, 0.0), (0.25, 0.0), (1.0, 0.0)]]
        );
    }
}

#[test]
fn shape_line_caps_and_joins_use_the_canvas_vocabulary() {
    // The DOCX model's stroke cap is a canvas name; DrawingML's `flat` /
    // `rnd` / `sq` would make the renderer reject the page.
    let cases = [
        ("butt", "round", "butt", Some("round")),
        ("round", "miter", "round", Some("miter")),
        ("square", "bevel", "square", Some("bevel")),
        ("bogus", "middle", "butt", Some("miter")),
        // Joins keep the reader's existing mapping (`none` as the default
        // miter), unchanged by the cap fix.
        ("butt", "none", "butt", Some("miter")),
    ];
    for (cap, join, want_cap, want_join) in cases {
        let automatic = format!(
            r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-width="0cm" svg:stroke-linecap="{cap}" draw:stroke-linejoin="{join}" draw:fill="none" style:wrap="run-through" style:run-through="background"/></style:style>"##
        );
        let body = r##"<text:p><draw:rect draw:style-name="gr1" text:anchor-type="paragraph" svg:x="1pt" svg:y="2pt" svg:width="50pt" svg:height="50pt"/>x</text:p>"##;
        let document = read_fixture(Fixture {
            automatic: &automatic,
            body,
            ..Fixture::default()
        });
        let p = paragraphs(&document.body)[0];
        let shape = p
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => Some(shape),
                _ => None,
            })
            .unwrap();
        assert_eq!(shape.stroke_cap.as_deref(), Some(want_cap), "{cap}");
        assert_eq!(shape.stroke_join.as_deref(), want_join, "{join}");
    }
}

#[test]
fn line_ends_follow_their_marker_outline_and_size() {
    // What LibreOffice writes for DOCX line ends on a 0.75 pt line: an oval
    // `w=lg len=sm`, an open arrow `w=sm len=lg` and a stealth `med`, with
    // marker names that do not say their kind.
    let styles = concat!(
        r##"<draw:marker draw:name="o" svg:viewBox="0 0 500 200" svg:d="M250 0l125 35 90 90 35 125-35 125-90 90-125 35-125-35-90-90-35-125 35-125 90-90z"/>"##,
        r##"<draw:marker draw:name="a" svg:viewBox="0 0 250 550" svg:d="M125 0l125 193-57 57-31-42v42h-75v-42l-31 42-56-57z"/>"##,
        r##"<draw:marker draw:name="s" svg:viewBox="0 0 300 300" svg:d="M150 0l150 300-150-120-150 120z"/>"##,
    );
    let automatic = concat!(
        r##"<style:style style:name="g1" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-width="0.026cm" draw:marker-start="o" draw:marker-start-width="0.35cm" draw:marker-end="a" draw:marker-end-width="0.175cm"/></style:style>"##,
        r##"<style:style style:name="g2" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-width="0.159cm" draw:marker-end="s" draw:marker-end-width="0.477cm"/></style:style>"##,
        r##"<style:style style:name="g3" style:family="graphic"><style:graphic-properties draw:stroke="solid" draw:marker-end="missing"/></style:style>"##,
    );
    let body = concat!(
        r##"<text:p><draw:line draw:style-name="g1" text:anchor-type="paragraph" svg:x1="0cm" svg:y1="0cm" svg:x2="5cm" svg:y2="0cm"/>"##,
        r##"<draw:line draw:style-name="g2" text:anchor-type="paragraph" svg:x1="0cm" svg:y1="1cm" svg:x2="5cm" svg:y2="1cm"/>"##,
        r##"<draw:line draw:style-name="g3" text:anchor-type="paragraph" svg:x1="0cm" svg:y1="2cm" svg:x2="5cm" svg:y2="2cm"/>x</text:p>"##,
    );
    let document = read_fixture(Fixture {
        styles,
        automatic,
        body,
        ..Fixture::default()
    });
    let shapes: Vec<_> = paragraphs(&document.body)[0]
        .runs
        .iter()
        .filter_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .collect();
    let end = |e: &Option<docx_model::LineEnd>| {
        let e = e.as_ref().unwrap();
        (e.r#type.clone(), e.w.clone(), e.len.clone())
    };
    let triple = |a: &str, b: &str, c: &str| (a.to_string(), b.to_string(), c.to_string());
    assert_eq!(end(&shapes[0].head_end), triple("oval", "lg", "sm"));
    assert_eq!(end(&shapes[0].tail_end), triple("arrow", "sm", "lg"));
    assert!(shapes[1].head_end.is_none());
    assert_eq!(end(&shapes[1].tail_end), triple("stealth", "med", "med"));
    // An undefined marker: LibreOffice's plain arrow at its 0.3 cm default
    // (4.25 e on a hairline's 2 pt base).
    assert_eq!(end(&shapes[2].tail_end), triple("triangle", "lg", "lg"));
}

#[test]
fn a_dashed_shape_line_takes_the_preset_of_its_pattern() {
    // The last one is not defined.
    let cases = [
        (
            r#"draw:dots1="1" draw:dots1-length="100%" draw:distance="100%""#,
            "sysDot",
        ),
        (
            r#"draw:dots1="1" draw:dots1-length="100%" draw:distance="300%""#,
            "dot",
        ),
        (
            r#"draw:dots1="1" draw:dots1-length="300%" draw:distance="100%""#,
            "sysDash",
        ),
        (
            r#"draw:dots1="1" draw:dots1-length="800%" draw:dots2="1" draw:dots2-length="100%" draw:distance="300%""#,
            "lgDashDot",
        ),
        ("", "dash"),
    ];
    for (pattern, preset) in cases {
        let styles = if pattern.is_empty() {
            String::new()
        } else {
            format!(r#"<draw:stroke-dash draw:name="d" draw:style="rect" {pattern}/>"#)
        };
        let document = read_fixture(Fixture {
            styles: &styles,
            automatic: r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:stroke="dash" draw:stroke-dash="d" draw:fill="none" style:wrap="run-through" style:run-through="background"/></style:style>"##,
            body: r##"<text:p><draw:rect draw:style-name="gr1" text:anchor-type="paragraph" svg:x="1pt" svg:y="2pt" svg:width="50pt" svg:height="50pt"/>x</text:p>"##,
            ..Fixture::default()
        });
        let dash = paragraphs(&document.body)[0]
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => shape.stroke_dash.clone(),
                _ => None,
            });
        assert_eq!(dash.as_deref(), Some(preset), "{pattern}");
    }
}

#[test]
fn drawings_hidden_from_display_draw_nothing() {
    // LibreOffice writes a Writer object that is neither visible nor
    // printable as `drawooo:display="none"` and draws it nowhere.
    let automatic = r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:stroke="solid" svg:stroke-linecap="butt" style:wrap="run-through" style:run-through="background"/></style:style>"##;
    let shapes = |display: &str| {
        let body = format!(
            r##"<text:p><draw:line xmlns:drawooo="http://openoffice.org/2010/draw" {display} draw:style-name="gr1" text:anchor-type="paragraph" svg:x1="0cm" svg:y1="0cm" svg:x2="0cm" svg:y2="5cm"/>x</text:p>"##
        );
        let document = read_fixture(Fixture {
            automatic,
            body: &body,
            ..Fixture::default()
        });
        paragraphs(&document.body)[0]
            .runs
            .iter()
            .filter(|run| matches!(run, DocRun::Shape(_)))
            .count()
    };
    assert_eq!(shapes(r#"drawooo:display="none""#), 0);
    assert_eq!(shapes(r#"draw:display="none""#), 0);
    assert_eq!(shapes(r#"drawooo:display="printer""#), 0);
    assert_eq!(shapes(r#"drawooo:display="screen""#), 1);
    assert_eq!(shapes(r#"drawooo:display="always""#), 1);
    assert_eq!(shapes(""), 1);
}

#[test]
fn page_anchored_drawings_hidden_from_display_register_no_page_object() {
    // The gate runs before page-object registration: a hidden page-anchored
    // drawing in a header adds nothing to the page, a visible one does.
    let page_objects = |display: &str| {
        let master = format!(
            r##"<style:header><text:p>h<draw:rect xmlns:drawooo="http://openoffice.org/2010/draw" {display} text:anchor-type="page" text:anchor-page-number="1" svg:width="1cm" svg:height="1cm"/></text:p></style:header>"##
        );
        read_fixture(Fixture {
            master: &master,
            body: "<text:p>x</text:p>",
            ..Fixture::default()
        })
        .page_objects
        .len()
    };
    assert_eq!(page_objects(r#"drawooo:display="none""#), 0);
    assert_eq!(page_objects(r#"draw:display="none""#), 0);
    assert_eq!(page_objects(""), 1);
}

#[test]
fn deeply_nested_content_stays_bounded() {
    let groups = format!(
        "<text:p>{}<draw:rect text:anchor-type=\"paragraph\" svg:width=\"1pt\" svg:height=\"1pt\"/>{}x</text:p>",
        "<draw:g text:anchor-type=\"paragraph\">".repeat(60),
        "</draw:g>".repeat(60)
    );
    let sections = format!(
        "{}<text:p>deep</text:p>{}",
        "<text:section text:name=\"s\">".repeat(60),
        "</text:section>".repeat(60)
    );
    for body in [groups, sections] {
        let styles = format!(
            r#"<office:document-styles {NS} office:version="1.3"><office:styles/><office:master-styles><style:master-page style:name="Standard"/></office:master-styles></office:document-styles>"#
        );
        let content = format!(
            r#"<office:document-content {NS} office:version="1.3"><office:body><office:text>{body}</office:text></office:body></office:document-content>"#
        );
        let files = [
            ("META-INF/manifest.xml", manifest(ODT, "")),
            ("styles.xml", styles),
            ("content.xml", content),
        ];
        let files: Vec<(&str, &[u8])> = files.iter().map(|(n, b)| (*n, b.as_bytes())).collect();
        let package = OdfPackage::open(
            package_bytes(ODT, &files),
            OoxmlFormat::Docx,
            PackageLimits::default(),
            &MEDIA_TYPES,
        )
        .unwrap();
        assert!(read(&package).err().unwrap().contains("content nesting"));
    }
}

#[test]
fn heading_styles_naming_a_list_style_override_outline_numbering() {
    let styles = r##"<style:style style:name="Plain" style:family="paragraph" style:list-style-name=""/><text:outline-style style:name="Outline"><text:outline-level-style text:level="1" style:num-format="1" style:num-suffix="."><style:list-level-properties text:list-level-position-and-space-mode="label-alignment"><style:list-level-label-alignment text:label-followed-by="space"/></style:list-level-properties></text:outline-level-style></text:outline-style>"##;
    let document = read_fixture(Fixture {
        styles,
        body: r#"<text:h text:outline-level="1">Numbered</text:h><text:h text:style-name="Plain" text:outline-level="1">Plain</text:h>"#,
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    assert_eq!(texts(p[0]), ["1.", " ", "Numbered"]);
    assert_eq!(texts(p[1]), ["Plain"]);
}

#[test]
fn page_backgrounds_draw_behind_every_page_and_paragraphs_indent_from_floats() {
    let document = read_fixture(Fixture {
        page: r##" fo:background-color="#ffeedd""##,
        body: "<text:p>x</text:p>",
        ..Fixture::default()
    });
    // No header region: the story carries only the background, and the
    // body margin is unchanged.
    assert!((document.section.margin_top - 20.0 * 72.0 / 25.4).abs() < 1e-6);
    let header = document.headers.default.as_ref().unwrap();
    let p = paragraphs(&header.body)[0];
    let DocRun::Shape(shape) = &p.runs[1] else {
        panic!()
    };
    assert!(shape.behind_doc);
    assert!((shape.width_pt - 210.0 * 72.0 / 25.4).abs() < 1e-6);
    assert!(
        matches!(&shape.fill, Some(docx_model::ShapeFill::Solid { color }) if color == "ffeedd")
    );
    assert!(paragraphs(&document.body)[0].indents_from_floats);
}

#[test]
fn an_unbalanced_section_ending_the_document_stays_the_last_section() {
    let automatic = r##"<style:style style:name="S2" style:family="section"><style:section-properties text:dont-balance-text-columns="true"><style:columns fo:column-count="2" fo:column-gap="12pt"/></style:section-properties></style:style>"##;
    let body = r##"<text:p>one</text:p><text:section text:name="s" text:style-name="S2"><text:p>two</text:p></text:section>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    // No continuous section follows (it would balance the columns), and
    // LibreOffice's per-column footnote areas are requested.
    assert_eq!(document.section.columns.as_ref().map(|c| c.count), Some(2));
    assert!(document
        .settings
        .as_ref()
        .is_some_and(|s| s.footnote_column_bands));
}

#[test]
fn column_counts_beyond_the_limit_are_refused() {
    let automatic = r##"<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="4000000000"/></style:section-properties></style:style>"##;
    let body =
        r##"<text:section text:name="s" text:style-name="S"><text:p>a</text:p></text:section>"##;
    let error = try_read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    })
    .err()
    .expect("refused");
    assert!(error.contains("column limit"), "{error}");
}

#[test]
fn page_columns_are_validated_before_any_is_read() {
    // Far more `style:column` children than the declared count: none is
    // collected past the count, and the layout falls back to equal columns.
    let children = r#"<style:column style:rel-width="1*"/>"#.repeat(50_000);
    let page = format!(
        r##"><style:columns fo:column-count="2" fo:column-gap="12pt">{children}</style:columns></style:page-layout-properties><style:header-style"##
    );
    let document = read_fixture(Fixture {
        page: &page,
        body: "<text:p>a</text:p>",
        ..Fixture::default()
    });
    let columns = document.section.columns.as_ref().unwrap();
    assert_eq!((columns.count, columns.cols.len()), (2, 2));
    assert!(columns.equal_width);
    // A count beyond the bound is refused on a page layout too.
    let page = r##"><style:columns fo:column-count="1025"/></style:page-layout-properties><style:header-style"##;
    let error = try_read_fixture(Fixture {
        page,
        body: "<text:p>a</text:p>",
        ..Fixture::default()
    })
    .err()
    .expect("refused");
    assert!(error.contains("column limit"), "{error}");
}

#[test]
fn the_initial_page_style_keeps_its_columns() {
    // §17.12 on the initial page style, with no master page named by the
    // body: its first section is laid out in the layout's columns.
    let page = r##"><style:columns fo:column-count="2" fo:column-gap="12pt"/></style:page-layout-properties><style:header-style"##;
    let document = read_fixture(Fixture {
        page,
        body: "<text:p>a</text:p>",
        ..Fixture::default()
    });
    assert_eq!(document.section.columns.as_ref().map(|c| c.count), Some(2));
}

#[test]
fn repeated_cells_stream_and_counts_beyond_the_grid_bound_are_refused() {
    let table = |cells: &str, rows: &str| {
        format!(
            r##"<table:table><table:table-column table:number-columns-repeated="2"/><table:table-row table:number-rows-repeated="{rows}"><table:table-cell table:number-columns-repeated="{cells}"><text:p>x</text:p></table:table-cell><table:table-cell table:number-columns-repeated="{cells}"/></table:table-row></table:table>"##
        )
    };
    let body = table("4", "3");
    let document = read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    });
    let BodyElement::Table(table_model) = &document.body[0] else {
        panic!("a table")
    };
    assert_eq!(table_model.rows.len(), 3);
    // The row is wider than the declared columns: the grid grows to it.
    assert_eq!(table_model.col_widths.len(), 8);
    assert!(table_model.rows.iter().all(|row| row.cells.len() == 8));
    // A row wider than the column bound, a repeat count past it and a row
    // count past the row bound are refused: no count is clipped.
    for (cells, rows, limit) in [
        ("600", "1", "table column limit"),
        ("1000000", "1", "table column limit"),
        ("99999999999999999999999999", "1", "table column limit"),
        ("1", "100001", "table row limit"),
        ("1", "99999999999999999999999999", "table row limit"),
    ] {
        let body = table(cells, rows);
        let error = try_read_fixture(Fixture {
            body: &body,
            ..Fixture::default()
        })
        .err()
        .expect("refused");
        assert!(error.contains(limit), "{error}");
    }
}

#[test]
fn cell_styles_continue_the_search_of_their_paragraphs() {
    // §16.2: a paragraph in a table cell continues its property search in
    // the cell's style, then the row's and the column's default cell
    // styles, before the paragraph default style; the paragraph's own style
    // stays first.
    let automatic = r##"<style:style style:name="Own" style:family="table-cell"><style:text-properties fo:color="#ff0000"/></style:style><style:style style:name="RowCell" style:family="table-cell"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:color="#00ff00" fo:font-size="20pt"/></style:style><style:style style:name="ColCell" style:family="table-cell"><style:paragraph-properties fo:text-align="end" fo:margin-left="10pt"/><style:text-properties fo:font-weight="bold"/></style:style><style:style style:name="P1" style:family="paragraph"><style:text-properties fo:font-size="8pt"/></style:style>"##;
    let body = r##"<table:table><table:table-column table:default-cell-style-name="ColCell"/><table:table-row table:default-cell-style-name="RowCell"><table:table-cell table:style-name="Own"><text:p>a</text:p><text:p text:style-name="P1">b</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell><text:p>c</text:p></table:table-cell></table:table-row></table:table><text:p>after</text:p>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let BodyElement::Table(table) = &document.body[0] else {
        panic!("a table")
    };
    let paragraph = |row: usize, index: usize| match &table.rows[row].cells[0].content[index] {
        CellElement::Paragraph(p) => p,
        _ => panic!("a paragraph"),
    };
    let a = paragraph(0, 0);
    let run = text_runs(a)[0];
    assert_eq!(run.color.as_deref(), Some("ff0000"));
    assert_eq!(run.font_size, 20.0);
    assert!(run.bold);
    assert_eq!(a.alignment, "center");
    assert_eq!(a.indent_left, 10.0);
    // The paragraph's own style wins over the cell's.
    assert_eq!(text_runs(paragraph(0, 1))[0].font_size, 8.0);
    // Without a row default: the column default.
    let c = paragraph(1, 0);
    assert_eq!(c.alignment, "right");
    assert!(text_runs(c)[0].bold);
    assert_eq!(text_runs(c)[0].color, None);
    // Outside the table nothing of the cell styles applies.
    let BodyElement::Paragraph(after) = &document.body[1] else {
        panic!("a paragraph")
    };
    assert_eq!((after.alignment.as_str(), after.indent_left), ("left", 0.0));
    assert!(!text_runs(after)[0].bold);
}

#[test]
fn shape_paragraphs_continue_their_search_in_the_graphic_style() {
    // §16.2: a paragraph in a drawing shape or a text frame continues its
    // search in the object's graphic style.
    let automatic = r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties draw:fill="none"/><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="30pt"/></style:style>"##;
    let body = r##"<text:p><draw:rect draw:style-name="gr1" text:anchor-type="paragraph" svg:width="80pt" svg:height="40pt"><text:p>in</text:p></draw:rect><draw:frame draw:style-name="gr1" text:anchor-type="paragraph" svg:width="80pt" svg:height="40pt"><draw:text-box><text:p>box</text:p></draw:text-box></draw:frame>x</text:p>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let shapes: Vec<&docx_model::ShapeRun> = paragraphs(&document.body)[0]
        .runs
        .iter()
        .filter_map(|run| match run {
            DocRun::Shape(shape) => Some(shape.as_ref()),
            _ => None,
        })
        .collect();
    let first = |shape: &docx_model::ShapeRun| match &shape.text_box_content[0] {
        TextBoxBlockWire::Body(BodyElement::Paragraph(p)) => {
            (p.alignment.clone(), text_runs(p)[0].font_size)
        }
        _ => panic!("a paragraph"),
    };
    assert_eq!(first(shapes[0]), ("center".to_string(), 30.0));
    assert_eq!(first(shapes[1]), ("center".to_string(), 30.0));
}

#[test]
fn spans_widen_the_grid_and_frames_follow_their_transform() {
    // A column span whose covered cells are left out still has its columns.
    let body = r##"<table:table><table:table-column/><table:table-row><table:table-cell table:number-columns-spanned="3"><text:p>a</text:p></table:table-cell></table:table-row></table:table><text:p><draw:frame text:anchor-type="paragraph" svg:width="60pt" svg:height="20pt" draw:transform="translate(20pt 30pt)"><draw:text-box><text:p>t</text:p></draw:text-box></draw:frame>x</text:p>"##;
    let document = read_fixture(Fixture {
        body,
        ..Fixture::default()
    });
    let BodyElement::Table(table) = &document.body[0] else {
        panic!("a table")
    };
    assert_eq!(table.col_widths.len(), 3);
    assert_eq!(table.rows[0].cells[0].col_span, 3);
    // `draw:transform` positions a frame as it positions a shape.
    let shape = paragraphs(&document.body)[0]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .unwrap();
    assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (20.0, 30.0));
}

#[test]
fn cells_take_row_then_column_default_cell_styles() {
    // §16.2: the cell's style, then its row's default cell style, then its
    // column's, then the family default, property by property.
    let automatic = r##"<style:style style:name="Own" style:family="table-cell"><style:table-cell-properties fo:padding="1pt"/></style:style><style:style style:name="RowCell" style:family="table-cell"><style:table-cell-properties fo:background-color="#ff0000" fo:padding="3pt"/></style:style><style:style style:name="ColCell" style:family="table-cell"><style:table-cell-properties fo:background-color="#0000ff" style:vertical-align="middle" fo:border="0.5pt solid #000000"/></style:style>"##;
    let body = r##"<table:table><table:table-column table:default-cell-style-name="ColCell" table:number-columns-repeated="2"/><table:table-row table:default-cell-style-name="RowCell"><table:table-cell table:style-name="Own"><text:p>a</text:p></table:table-cell><table:table-cell><text:p>b</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell><text:p>c</text:p></table:table-cell><table:table-cell table:style-name="Own"><text:p>d</text:p></table:table-cell></table:table-row></table:table>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let BodyElement::Table(table) = &document.body[0] else {
        panic!("a table")
    };
    let cell = |row: usize, column: usize| &table.rows[row].cells[column];
    // Own padding over the row default's; background from the row default
    // over the column default's; alignment and border from the column.
    assert_eq!(cell(0, 0).margin_top, Some(1.0));
    assert_eq!(cell(0, 0).background.as_deref(), Some("ff0000"));
    assert_eq!(cell(0, 0).v_align, "center");
    assert!(cell(0, 0).borders.top.is_some());
    assert_eq!(cell(0, 1).margin_top, Some(3.0));
    assert_eq!(cell(0, 1).background.as_deref(), Some("ff0000"));
    // Without a row default: the column default.
    assert_eq!(cell(1, 0).background.as_deref(), Some("0000ff"));
    assert_eq!(cell(1, 0).margin_top, Some(0.0));
    assert_eq!(cell(1, 1).margin_top, Some(1.0));
    assert_eq!(cell(1, 1).v_align, "center");
}

#[test]
fn hidden_paragraph_fields_hide_their_paragraph() {
    let body = r##"<text:p>shown</text:p><text:p><text:hidden-paragraph text:condition="ooow:1" text:is-hidden="true"/>hidden</text:p><text:p><text:span><text:hidden-paragraph text:condition="ooow:0" text:is-hidden="false"/>kept</text:span></text:p>"##;
    let document = read_fixture(Fixture {
        body,
        ..Fixture::default()
    });
    let shown: Vec<Vec<String>> = paragraphs(&document.body)
        .iter()
        .map(|p| texts(p))
        .collect();
    assert_eq!(shown, [vec!["shown".to_string()], vec!["kept".to_string()]]);
    // §7.7.11: a field whose condition is true hides the paragraph unless
    // the paragraph holds another whose condition is false.
    let body = r##"<text:p><text:hidden-paragraph text:condition="ooow:1" text:is-hidden="true"/>both<text:span><text:hidden-paragraph text:condition="ooow:0" text:is-hidden="false"/></text:span></text:p><text:p><text:hidden-paragraph text:is-hidden="true"/><text:hidden-paragraph text:is-hidden="true"/>gone</text:p>"##;
    let document = read_fixture(Fixture {
        body,
        ..Fixture::default()
    });
    let shown: Vec<Vec<String>> = paragraphs(&document.body)
        .iter()
        .map(|p| texts(p))
        .collect();
    assert_eq!(shown, [vec!["both".to_string()]]);
}

#[test]
fn list_numbers_keep_the_counter_bound() {
    let read = |start: &str| {
        let styles = format!(
            r##"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-format="a" style:num-letter-sync="true" text:start-value="{start}"/><text:list-level-style-number text:level="2" style:num-format="a" style:num-letter-sync="true" text:start-value="{start}"/><text:list-level-style-number text:level="3" style:num-format="a" style:num-letter-sync="true" text:start-value="{start}" text:display-levels="3"/></text:list-style>"##
        );
        let body = r##"<text:list text:style-name="L"><text:list-item><text:list><text:list-item><text:list><text:list-item><text:p>deep</text:p></text:list-item><text:list-item><text:p>next</text:p></text:list-item></text:list></text:list-item></text:list></text:list-item></text:list>"##;
        try_read_fixture(Fixture {
            styles: &styles,
            body,
            ..Fixture::default()
        })
    };
    // Phantom ancestors take their level's start: three components of at
    // most MAX_COUNTED / 26 + 1 letters each.
    let (document, _) = read("999999").unwrap();
    let label = texts(paragraphs(&document.body)[0])[0].clone();
    assert!(label.len() > 3 * 30_000 && label.len() <= 3 * (1_000_000 / 26 + 2));
    // A start beyond the bound, and a counter counting past it, are
    // refused: no number is clipped.
    for start in [
        "1000000",
        "1000001",
        "4294967295",
        "99999999999999999999999",
    ] {
        let error = read(start).err().expect("refused");
        assert!(error.contains("list number limit"), "{error}");
    }
}

#[test]
fn copies_are_measured_whatever_makes_them() {
    // One 4 MiB target around alternating Latin and Asian characters: each
    // emitted run owns a copy of the target, so the copies reach the model
    // limit instead of retaining gigabytes.
    let href = "x".repeat(4 << 20);
    let text = "aあ".repeat(200);
    let body =
        format!(r##"<text:p><text:a xlink:href="https://e/{href}">{text}</text:a></text:p>"##);
    let error = try_read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    })
    .err()
    .expect("refused");
    assert!(error.contains("model size limit"), "{error}");
    // A header story is copied into every section: the copies are measured
    // like everything else (20 sections of a 64 KiB header pass 1 MiB).
    let master = format!(
        "<style:header><text:p>{}</text:p></style:header>",
        "h".repeat(64 << 10)
    );
    let automatic = r##"<style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2"/></style:section-properties></style:style>"##;
    let body = r##"<text:section text:name="s" text:style-name="S"><text:p>a</text:p></text:section><text:p>b</text:p>"##.repeat(10);
    let error = try_read_fixture_within(
        Fixture {
            master: &master,
            automatic,
            body: &body,
            ..Fixture::default()
        },
        1 << 20,
    )
    .err()
    .expect("refused");
    assert!(error.contains("model size limit"), "{error}");
}

#[test]
fn a_read_reports_what_it_held_and_the_limit_rejects() {
    let body = "<text:p>some text</text:p>".repeat(1000);
    let fixture = || Fixture {
        body: &body,
        ..Fixture::default()
    };
    let package = fixture_package(fixture());
    let (document, peak, work) = read_measured(&package, MAX_MODEL_BYTES);
    let (document, _) = document.unwrap();
    assert_eq!(document.body.len(), 1000);
    // The measured peak covers what the returned model holds: at least a
    // paragraph record and a run record per paragraph.
    let floor = 1000 * (std::mem::size_of::<DocParagraph>() + std::mem::size_of::<TextRun>());
    assert!(peak >= floor, "{peak} < {floor}");
    assert!(work >= 1000);
    // The same document under a limit below what it holds is refused.
    let error = read_within(&package, floor / 2).err().expect("refused");
    assert!(error.contains("model size limit"), "{error}");
}

#[test]
fn repeated_rows_take_steps_for_the_source_they_reread() {
    // A row whose cell holds about 100 KB of ignored markup, repeated to the
    // row bound: each pass walks the markup again, so the repetitions reach
    // the work bound instead of walking 400 million nodes.
    let filler = "<text:soft-page-break/>".repeat(4_000);
    let body = format!(
        r##"<table:table><table:table-column/><table:table-row table:number-rows-repeated="100000"><table:table-cell>{filler}</table:table-cell></table:table-row></table:table>"##
    );
    let error = try_read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    })
    .err()
    .expect("refused");
    assert!(error.contains("reading work limit"), "{error}");
}

#[test]
fn counts_beyond_their_bounds_are_refused_not_clipped() {
    // `text:c` within the paragraph bound is exact; beyond it, refused.
    let document = read_fixture(Fixture {
        body: r#"<text:p>a<text:s text:c="5000"/>b</text:p>"#,
        ..Fixture::default()
    });
    assert_eq!(texts(paragraphs(&document.body)[0])[0].len(), 5002);
    for count in ["1000001", "99999999999999999999999999"] {
        let body = format!(r#"<text:p>a<text:s text:c="{count}"/>b</text:p>"#);
        let error = try_read_fixture(Fixture {
            body: &body,
            ..Fixture::default()
        })
        .err()
        .expect("refused");
        assert!(error.contains("paragraph character limit"), "{error}");
    }
}

#[test]
fn shape_equations_and_modifiers_are_bounded() {
    let shape = |equations: usize, modifiers: usize| {
        format!(
            r##"<text:p><draw:custom-shape text:anchor-type="paragraph" svg:width="50pt" svg:height="50pt"><draw:enhanced-geometry svg:viewBox="0 0 21600 21600" draw:modifiers="{}" draw:enhanced-path="M $1 0 L 21600 21600 0 ?f1 Z N">{}</draw:enhanced-geometry></draw:custom-shape>x</text:p>"##,
            "5400 ".repeat(modifiers),
            (0..equations)
                .map(|i| format!(r#"<draw:equation draw:name="f{i}" draw:formula="{i}"/>"#))
                .collect::<String>()
        )
    };
    // Unreferenced definitions count: the bound is on what a shape defines.
    let body = shape(4096, 3);
    assert!(try_read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    })
    .is_ok());
    let body = shape(4097, 3);
    let error = try_read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    })
    .err()
    .expect("refused");
    assert!(error.contains("shape equation limit"), "{error}");
    // Modifiers are held as numbers, measured like everything else: two
    // million of them (16 MiB) do not fit a 4 MiB read.
    let body = shape(2, 2_000_000);
    let error = try_read_fixture_within(
        Fixture {
            body: &body,
            ..Fixture::default()
        },
        4 << 20,
    )
    .err()
    .expect("refused");
    assert!(error.contains("model size limit"), "{error}");
}

#[test]
fn an_explicit_transparent_page_background_overrides_the_default() {
    // §16.8: the default page layout supplies what a page layout leaves
    // unspecified; an explicit `transparent` is specified.
    let styles = r##"<style:default-page-layout><style:page-layout-properties fo:background-color="#ff0000"/></style:default-page-layout>"##;
    let background = |page: &str| {
        let document = read_fixture(Fixture {
            styles,
            page,
            body: "<text:p>x</text:p>",
            ..Fixture::default()
        });
        let header = document.headers.default.as_ref().unwrap();
        paragraphs(&header.body).iter().find_map(|p| {
            p.runs.iter().find_map(|run| match run {
                DocRun::Shape(shape) => shape.fill.clone(),
                _ => None,
            })
        })
    };
    assert!(
        matches!(background(""), Some(docx_model::ShapeFill::Solid { color }) if color == "ff0000")
    );
    assert!(background(r#" fo:background-color="transparent""#).is_none());
    assert!(matches!(
        background(r##" fo:background-color="#00ff00""##),
        Some(docx_model::ShapeFill::Solid { color }) if color == "00ff00"
    ));
}

#[test]
fn page_layouts_resolve_over_the_default_property_by_property() {
    // §16.8: the default supplies what the layout leaves unspecified, and
    // the layout is resolved from the merged properties: an explicit
    // horizontal writing mode and `border="none"` replace the default's,
    // and inherited relative columns divide the layout's own text width.
    let styles = r##"<style:default-page-layout><style:page-layout-properties fo:page-width="500pt" fo:margin="50pt" style:writing-mode="tb-rl" fo:border="2pt solid #000000" style:num-format="i"><style:columns fo:column-count="2"><style:column style:rel-width="3*"/><style:column style:rel-width="1*"/></style:columns></style:page-layout-properties></style:default-page-layout>"##;
    let read = |page: &str| {
        read_fixture(Fixture {
            styles,
            page,
            body: "<text:p>x</text:p>",
            ..Fixture::default()
        })
    };
    let inherited = read("");
    assert_eq!(inherited.section.text_direction.as_deref(), Some("tbRl"));
    assert!(inherited.section.page_borders.is_some());
    // The fixture's page is 210 mm wide with 25 mm margins; the border adds
    // 2 pt on each side.
    let width = 160.0 * 72.0 / 25.4 - 4.0;
    let columns = inherited.section.columns.as_ref().unwrap();
    assert!((columns.cols[0].width_pt - width * 0.75).abs() < 1e-6);
    assert!((columns.cols[1].width_pt - width * 0.25).abs() < 1e-6);
    assert_eq!(
        inherited
            .section
            .page_num_type
            .as_ref()
            .unwrap()
            .fmt
            .as_deref(),
        Some("lowerRoman")
    );
    let own = read(r#" style:writing-mode="lr-tb" fo:border="none""#);
    assert_eq!(own.section.text_direction, None);
    assert!(own.section.page_borders.is_none());
    assert!((own.section.margin_left - 25.0 * 72.0 / 25.4).abs() < 1e-6);
    // One side specified: the other sides keep the default's border.
    let side = read(r#" fo:border-top="none""#);
    let borders = side.section.page_borders.as_ref().unwrap();
    assert!(borders.top.is_none() && borders.left.is_some());
}

#[test]
fn shorthands_replace_inherited_sides_and_sections_inherit() {
    // A shorthand is its four sides: a layout's `fo:margin` replaces the
    // default layout's side, a style's replaces its parent's.
    let styles = r##"<style:default-page-layout><style:page-layout-properties fo:margin-left="50pt" fo:border-left="2pt solid #000000"/></style:default-page-layout><style:style style:name="Base" style:family="paragraph"><style:paragraph-properties fo:margin-left="30pt" fo:margin-right="7pt"/></style:style><style:style style:name="Child" style:family="paragraph" style:parent-style-name="Base"><style:paragraph-properties fo:margin="4pt" fo:margin-right="9pt"/></style:style><style:style style:name="Cols" style:family="section"><style:section-properties fo:margin-left="11pt"><style:columns fo:column-count="2"/></style:section-properties></style:style>"##;
    let automatic = r##"<style:style style:name="Sect1" style:family="section" style:parent-style-name="Cols"/>"##;
    let body = r##"<text:p text:style-name="Child">a</text:p><text:section text:name="s" text:style-name="Sect1"><text:p>b</text:p></text:section>"##;
    let document = read_fixture(Fixture {
        styles,
        automatic,
        page: r#" fo:margin="10pt" fo:border="none""#,
        body,
        ..Fixture::default()
    });
    let first = paragraphs(&document.body)[0];
    assert_eq!((first.indent_left, first.indent_right), (4.0, 9.0));
    // A section style inherits its parent's columns and margins (§16.2).
    let in_section = paragraphs(&document.body)[1];
    assert_eq!(in_section.indent_left, 11.0);
    assert!(document.body.iter().any(|element| matches!(
        element,
        BodyElement::SectionBreak { columns: Some(columns), .. } if columns.count == 2
    )));
    // (The fixture layout sets its own sides, which win over its shorthand.)
    assert!((document.section.margin_left - 25.0 * 72.0 / 25.4).abs() < 1e-6);
    assert!(document.section.page_borders.is_none());
}

#[test]
fn single_column_sections_and_table_page_numbers() {
    // §17.12: a section style that writes one column sets it inside a
    // two-column page; the page's columns return after it.
    let page = r##"><style:columns fo:column-count="2" fo:column-gap="12pt"/></style:page-layout-properties><style:header-style"##;
    let automatic = r##"<style:style style:name="One" style:family="section"><style:section-properties><style:columns fo:column-count="1"/></style:section-properties></style:style><style:style style:name="T" style:family="table" style:master-page-name="Standard"><style:table-properties style:page-number="5"/></style:style><style:style style:name="Ruby" style:family="text" style:parent-style-name="RubyBase"><style:text-properties fo:font-size="50%"/></style:style>"##;
    let styles = r##"<style:style style:name="RubyBase" style:family="text"><style:text-properties fo:font-size="20pt"/></style:style>"##;
    let body = r##"<text:p>a</text:p><text:section text:name="s" text:style-name="One"><text:p>b</text:p></text:section><text:p><text:ruby><text:ruby-base>c</text:ruby-base><text:ruby-text text:style-name="Ruby">r</text:ruby-text></text:ruby></text:p><table:table table:style-name="T"><table:table-column/><table:table-row><table:table-cell><text:p>t</text:p></table:table-cell></table:table-row></table:table>"##;
    let document = read_fixture(Fixture {
        styles,
        automatic,
        page,
        body,
        ..Fixture::default()
    });
    let breaks: Vec<(Option<usize>, Option<i64>)> = document
        .body
        .iter()
        .filter_map(|element| match element {
            BodyElement::SectionBreak {
                columns,
                page_num_type,
                ..
            } => Some((
                columns.as_ref().map(|c| c.count),
                page_num_type.as_ref().and_then(|p| p.start),
            )),
            _ => None,
        })
        .collect();
    // Two columns, one column (the section), two columns again, then the
    // table's page style, whose page count restarts at 5 (§20.328).
    assert_eq!(
        breaks.iter().map(|b| b.0).collect::<Vec<_>>(),
        [Some(2), None, Some(2)]
    );
    assert_eq!(
        document
            .section
            .page_num_type
            .as_ref()
            .and_then(|p| p.start),
        Some(5)
    );
    // A ruby text style's percentage refers to its parent style's size.
    let ruby = paragraphs(&document.body)
        .iter()
        .flat_map(|p| text_runs(p))
        .find_map(|run| run.ruby.as_ref())
        .unwrap();
    assert_eq!(ruby.font_size_pt, 10.0);
}

#[test]
fn text_box_minimum_heights_replace_the_frame_height() {
    let height = |frame: &str, text_box: &str| {
        let body = format!(
            r##"<text:p><draw:frame text:anchor-type="paragraph" svg:width="60pt"{frame}><draw:text-box{text_box}><text:p>t</text:p></draw:text-box></draw:frame>x</text:p>"##
        );
        let document = read_fixture(Fixture {
            body: &body,
            ..Fixture::default()
        });
        paragraphs(&document.body)[0]
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => Some(shape.height_pt),
                _ => None,
            })
            .unwrap()
    };
    // §19.240: the text box's minimum height is the height, zero included
    // (LibreOffice writes `fo:min-height="0cm"` for a frame that grows);
    // without any height the box starts at one line.
    assert_eq!(
        height(r#" svg:height="50pt""#, r#" fo:min-height="80pt""#),
        80.0
    );
    assert_eq!(
        height(r#" svg:height="50pt""#, r#" fo:min-height="0cm""#),
        0.0
    );
    assert_eq!(height("", r#" fo:min-height="0cm""#), 0.0);
    assert_eq!(height(r#" svg:height="50pt""#, ""), 50.0);
    assert_eq!(height("", ""), 12.0);
}

#[test]
fn transforms_compose_in_order() {
    let corner = |transform: &str| {
        let body = format!(
            r##"<text:p><draw:frame text:anchor-type="paragraph" svg:width="60pt" svg:height="20pt" draw:transform="{transform}"><draw:text-box><text:p>t</text:p></draw:text-box></draw:frame>x</text:p>"##
        );
        let document = read_fixture(Fixture {
            body: &body,
            ..Fixture::default()
        });
        let shape = paragraphs(&document.body)[0]
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => {
                    Some((shape.anchor_x_pt, shape.anchor_y_pt, shape.rotation))
                }
                _ => None,
            })
            .unwrap();
        shape
    };
    let close = |a: (f64, f64, f64), b: (f64, f64, f64)| {
        (a.0 - b.0).abs() < 1e-6 && (a.1 - b.1).abs() < 1e-6 && (a.2 - b.2).abs() < 1e-6
    };
    assert!(close(
        corner("translate(10pt 20pt) translate(5pt 6pt)"),
        (15.0, 26.0, 0.0)
    ));
    assert!(close(corner("matrix(1 0 0 1 7pt 8pt)"), (7.0, 8.0, 0.0)));
    // LibreOffice's quarter turn (radians, counter-clockwise): the 60 x 20
    // box's centre goes to (10, -30), then the translation.
    assert!(close(
        corner("rotate (1.5707963267949) translate (100pt 200pt)"),
        (80.0, 160.0, 270.0)
    ));
    // Any transform positions the box, about the origin of its coordinate
    // system: a scale moves the centre (30, 10) to (60, 20).
    assert!(close(corner("scale(2)"), (30.0, 10.0, 0.0)));
    // The same turn after the translation turns the translation too.
    assert!(close(
        corner("translate (100pt 200pt) rotate (1.5707963267949)"),
        (180.0, -140.0, 270.0)
    ));
}

#[test]
fn custom_shape_text_stays_in_its_text_area() {
    let insets = |geometry: &str| {
        let document = read_fixture(Fixture {
            automatic: r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties fo:padding-left="5pt"/></style:style>"##,
            body: &format!(
                r##"<text:p><draw:custom-shape xmlns:drawooo="http://openoffice.org/2010/draw" draw:style-name="gr1" text:anchor-type="paragraph" svg:width="100pt" svg:height="50pt"><text:p>a</text:p><draw:enhanced-geometry {geometry}><draw:equation draw:name="w" draw:formula="logwidth/4"/><draw:equation draw:name="h" draw:formula="logheight/2"/></draw:enhanced-geometry></draw:custom-shape>x</text:p>"##
            ),
            ..Fixture::default()
        });
        let shape = only_shape(&document);
        [
            shape.text_inset_l,
            shape.text_inset_t,
            shape.text_inset_r,
            shape.text_inset_b,
        ]
        .map(|v| (v * 1000.0).round() / 1000.0)
    };
    let path = r##"draw:enhanced-path="M 0 0 L 100 100 N""##;
    let view = r##"svg:viewBox="0 0 100 100""##;
    // The first of two areas counts.
    let area = r##"draw:text-areas="10 20 70 100 0 0 1 1""##;
    assert_eq!(
        insets(&format!("{view} {area} {path}")),
        [15.0, 10.0, 30.0, 0.0]
    );
    // It is mirrored with the shape; the turn of a vertically mirrored
    // shape's text mirrors both axes once more.
    let mirrored = |mirrors: &str| insets(&format!("{view} {area} {path} {mirrors}"));
    let (across, down) = (
        r##"draw:mirror-horizontal="true""##,
        r##"draw:mirror-vertical="true""##,
    );
    assert_eq!(mirrored(across), [35.0, 10.0, 10.0, 0.0]);
    assert_eq!(mirrored(down), [35.0, 10.0, 10.0, 0.0]);
    assert_eq!(
        mirrored(&format!("{across} {down}")),
        [15.0, 10.0, 30.0, 0.0]
    );
    // In the shape's own size, also where the path has other units.
    assert_eq!(
        insets(&format!(
            r##"svg:viewBox="0 0 0 0" drawooo:sub-view-size="100 100" draw:text-areas="?w ?h logwidth logheight" {path}"##
        )),
        [30.0, 25.0, 0.0, 0.0]
    );
    assert_eq!(insets(&format!("{view} {path}")), [5.0, 0.0, 0.0, 0.0]);
    // An area that is none leaves the text the whole box.
    for area in ["50 50 50 50", "a b c d", "0 0 1e999 100", "70 100 10 20"] {
        assert_eq!(
            insets(&format!(r##"{view} draw:text-areas="{area}" {path}"##)),
            [5.0, 0.0, 0.0, 0.0],
            "{area}"
        );
    }
}

#[test]
fn group_members_keep_their_order() {
    // Later members paint over earlier ones: a grouped card is a filled
    // shape with a text shape on it.
    let member =
        |x: u32| format!(r##"<draw:rect svg:x="{x}pt" svg:width="80pt" svg:height="20pt"/>"##);
    let group = |attributes: &str| {
        format!(
            r##"<draw:g {attributes}>{}<draw:g>{}{}</draw:g>{}</draw:g>"##,
            member(1),
            member(2),
            member(3),
            member(4)
        )
    };
    let order = |elements: &[BodyElement]| -> Vec<f64> {
        paragraphs(elements)
            .iter()
            .flat_map(|p| &p.runs)
            .filter_map(|run| match run {
                DocRun::Shape(shape) => Some(shape.anchor_x_pt),
                _ => None,
            })
            .collect()
    };
    let document = read_fixture(Fixture {
        body: &format!(
            "<text:p>{}x</text:p>",
            group(r##"text:anchor-type="paragraph""##)
        ),
        ..Fixture::default()
    });
    assert_eq!(order(&document.body), [1.0, 2.0, 3.0, 4.0]);
    let document = read_fixture(Fixture {
        body: &format!(
            "{}<text:p>x</text:p>",
            group(r##"text:anchor-type="page" text:anchor-page-number="1""##)
        ),
        ..Fixture::default()
    });
    let on_page: Vec<f64> = document
        .page_objects
        .iter()
        .flat_map(|object| order(&object.body))
        .collect();
    assert_eq!(on_page, [1.0, 2.0, 3.0, 4.0]);
}

#[test]
fn shape_text_takes_nothing_from_its_text_style() {
    // LibreOffice Writer writes its drawing defaults (18 pt) in the style
    // `draw:text-style-name` names and draws the text without them.
    let automatic = r##"<style:style style:name="PT" style:family="paragraph"><style:paragraph-properties fo:text-align="center"/><style:text-properties fo:font-size="18pt"/></style:style><style:style style:name="P9" style:family="paragraph"><style:text-properties fo:font-size="9pt"/></style:style>"##;
    let styles = r##"<style:default-style style:family="paragraph"><style:text-properties fo:font-size="11pt"/></style:default-style>"##;
    for body in [
        r##"<text:p><draw:rect draw:text-style-name="PT" text:anchor-type="paragraph" svg:width="80pt" svg:height="40pt"><text:p>a</text:p><text:p text:style-name="P9">b</text:p></draw:rect>x</text:p>"##,
        r##"<text:p><draw:frame draw:text-style-name="PT" text:anchor-type="paragraph" svg:width="80pt" svg:height="40pt"><draw:text-box><text:p>a</text:p><text:p text:style-name="P9">b</text:p></draw:text-box></draw:frame>x</text:p>"##,
    ] {
        let document = read_fixture(Fixture {
            automatic,
            styles,
            body,
            ..Fixture::default()
        });
        let shape = only_shape(&document);
        let paragraph = |index: usize| match &shape.text_box_content[index] {
            TextBoxBlockWire::Body(BodyElement::Paragraph(p)) => p,
            _ => panic!("a paragraph"),
        };
        assert_eq!(text_runs(paragraph(0))[0].font_size, 11.0);
        assert_eq!(paragraph(0).alignment, "left");
        assert_eq!(text_runs(paragraph(1))[0].font_size, 9.0);
    }
}

#[test]
fn group_members_are_placed_by_their_group_and_their_offsets() {
    // As LibreOffice writes a grouped Word shape with text: the member's
    // style inherits a frame style's alignment, relation and wrap; the group
    // is anchored to the page and lies over the text.
    let automatic = r##"<style:style style:name="Fr" style:family="graphic"><style:graphic-properties style:wrap="parallel" fo:margin-left="9pt" style:horizontal-pos="center" style:horizontal-rel="paragraph-content" style:vertical-pos="top" style:vertical-rel="paragraph-content"/></style:style><style:style style:name="gr2" style:family="graphic" style:parent-style-name="Fr"/><style:style style:name="gr1" style:family="graphic"><style:graphic-properties style:wrap="run-through" style:run-through="background" style:horizontal-pos="from-left" style:horizontal-rel="page" style:vertical-pos="from-top" style:vertical-rel="page"/></style:style>"##;
    let member = |anchor: &str| {
        format!(
            r##"<text:p><draw:g text:anchor-type="{anchor}" draw:z-index="7" draw:style-name="gr1"><draw:rect draw:style-name="gr2" svg:x="30pt" svg:y="40pt" svg:width="80pt" svg:height="20pt"><text:p>a</text:p></draw:rect></draw:g>x</text:p>"##
        )
    };
    let document = read_fixture(Fixture {
        automatic,
        body: &member("char"),
        ..Fixture::default()
    });
    let shape = only_shape(&document);
    assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (30.0, 40.0));
    assert_eq!(
        (&shape.anchor_x_align, &shape.anchor_y_align),
        (&None, &None)
    );
    assert_eq!(shape.anchor_x_relative_from.as_deref(), Some("page"));
    assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("page"));
    assert_eq!(shape.wrap_mode.as_deref(), Some("none"));
    assert_eq!(shape.dist_left, 0.0);
    assert!(shape.behind_doc);
    assert_eq!(shape.z_order, 251_658_240 + 7);
    // A group that may not cover other objects, right in the text area: its
    // members still cover each other, and their offsets, which do not count
    // from that area, stay beside the anchor.
    let document = read_fixture(Fixture {
        automatic: &automatic
            .replace(
                r##"style:horizontal-pos="from-left" style:horizontal-rel="page""##,
                r##"style:horizontal-pos="right" style:horizontal-rel="page-content""##,
            )
            .replace(
                r##"style:run-through="background""##,
                r##"loext:allow-overlap="false""##,
            ),
        body: &member("char"),
        ..Fixture::default()
    });
    let shape = only_shape(&document);
    assert!(
        shape
            .anchor_acquisition
            .as_ref()
            .unwrap()
            .behavior
            .allow_overlap
            == Some(true)
    );
    assert_eq!(shape.anchor_x_pt, 30.0);
    assert_eq!(shape.anchor_x_relative_from.as_deref(), Some("column"));
    assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("page"));
}

#[test]
fn automatic_text_contrasts_with_the_fill_of_its_shape() {
    // The colours LibreOffice 26.8 paints automatic text in, on a shape and
    // on a text frame alike.
    let styles = r##"<draw:gradient draw:name="G" draw:start-color="#000000" draw:end-color="#ffffff"/><draw:gradient draw:name="L" draw:start-color="#ffffff" draw:end-color="#e0e0e0"/><draw:hatch draw:name="K" draw:color="#000000"/><draw:hatch draw:name="Y" draw:color="#ffff00"/>"##;
    let read = |fill: &str, body: &str| {
        read_fixture(Fixture {
            styles,
            automatic: &format!(
                r##"<style:style style:name="S" style:family="graphic"><style:graphic-properties {fill}/></style:style><style:style style:name="N" style:family="graphic"><style:graphic-properties draw:fill="none"/></style:style><style:style style:name="W" style:family="paragraph"><style:paragraph-properties fo:background-color="#ffffff"/></style:style><style:style style:name="T" style:family="text"><style:text-properties fo:background-color="#ffffff"/></style:style><style:style style:name="R" style:family="text"><style:text-properties fo:color="#ff0000"/></style:style>"##
            ),
            body,
            ..Fixture::default()
        })
    };
    let shape = |style: &str, text: &str| {
        format!(
            r##"<draw:rect draw:style-name="{style}" text:anchor-type="as-char" svg:width="80pt" svg:height="40pt">{text}</draw:rect>"##
        )
    };
    let frame = |style: &str, text: &str| {
        format!(
            r##"<draw:frame draw:style-name="{style}" text:anchor-type="as-char" svg:width="80pt" svg:height="40pt"><draw:text-box>{text}</draw:text-box></draw:frame>"##
        )
    };
    let first = |document: &Document| -> docx_model::ShapeRun {
        paragraphs(&document.body)[0]
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => Some(shape.as_ref().clone()),
                _ => None,
            })
            .expect("a shape")
    };
    let content = |shape: &docx_model::ShapeRun| -> DocParagraph {
        match &shape.text_box_content[0] {
            TextBoxBlockWire::Body(BodyElement::Paragraph(p)) => p.as_ref().clone(),
            _ => panic!("a paragraph"),
        }
    };
    let colors = |paragraph: &DocParagraph| -> Vec<Option<String>> {
        paragraph
            .runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Text(text) => Some(text.color.clone()),
                DocRun::Field(field) => Some(field.color.clone()),
                _ => None,
            })
            .collect()
    };
    let (white, black) = (Some("ffffff".to_string()), Some("000000".to_string()));
    let black_fill = r##"draw:fill="solid" draw:fill-color="#000000""##;
    for (fill, expected) in [
        (black_fill.to_string(), &white),
        (black_fill.replace("000000", "a0a0a0"), &black),
        // A transparent fill lies on white.
        (format!(r#"{black_fill} draw:opacity="38%""#), &white),
        (format!(r#"{black_fill} draw:opacity="37%""#), &black),
        (
            r#"draw:fill="gradient" draw:fill-gradient-name="G""#.into(),
            &white,
        ),
        (
            r#"draw:fill="gradient" draw:fill-gradient-name="L""#.into(),
            &black,
        ),
        (
            r#"draw:fill="hatch" draw:fill-hatch-name="K""#.into(),
            &white,
        ),
        (
            r#"draw:fill="hatch" draw:fill-hatch-name="Y""#.into(),
            &black,
        ),
        (r#"draw:fill="none""#.into(), &None),
    ] {
        for wrap in [&shape as &dyn Fn(&str, &str) -> String, &frame] {
            let body = format!("<text:p>{}</text:p>", wrap("S", "<text:p>a</text:p>"));
            let paragraph = content(&first(&read(&fill, &body)));
            assert_eq!(colors(&paragraph), std::slice::from_ref(expected), "{fill}");
            assert_eq!(paragraph.shading, None);
        }
    }
    // A background or a colour of the text's own stays; a field takes the
    // contrast like text.
    let text = r##"<text:p>a<text:span text:style-name="T">b</text:span><text:span text:style-name="R">c</text:span><text:page-number>1</text:page-number></text:p>"##;
    let body = format!("<text:p>{}</text:p>", frame("S", text));
    let paragraph = content(&first(&read(black_fill, &body)));
    assert_eq!(
        colors(&paragraph),
        [
            white.clone(),
            black.clone(),
            Some("ff0000".into()),
            white.clone()
        ]
    );
    let body = format!(
        "<text:p>{}</text:p>",
        frame("S", r#"<text:p text:style-name="W">a</text:p>"#)
    );
    assert_eq!(colors(&content(&first(&read(black_fill, &body)))), [black]);
    // A frame without a fill lies on the frame that holds it; the text of a
    // shape without one does not look further.
    for (inner, expected) in [
        (frame("N", "<text:p>a</text:p>"), white),
        (shape("N", "<text:p>a</text:p>"), None),
    ] {
        let body = format!(
            "<text:p>{}x</text:p>",
            frame("S", &format!("<text:p>{inner}</text:p>"))
        );
        let document = read(black_fill, &body);
        let held = content(&first(&document));
        let DocRun::Shape(inner) = held
            .runs
            .iter()
            .find(|r| matches!(r, DocRun::Shape(_)))
            .unwrap()
        else {
            unreachable!()
        };
        assert_eq!(colors(&content(inner)), [expected]);
        // The text beside it lies on the page.
        assert_eq!(colors(paragraphs(&document.body)[0]), [None]);
    }
}

#[test]
fn text_wraps_a_group_as_one_object() {
    // Two shapes apart, one of them turned by a quarter, in a nested group.
    let read = |wrap: &str| {
        let document = read_fixture(Fixture {
            automatic: &format!(
                r##"<style:style style:name="gr1" style:family="graphic"><style:graphic-properties style:wrap="{wrap}" fo:margin-left="9pt"/></style:style>"##
            ),
            body: r##"<text:p><draw:g text:anchor-type="char" draw:style-name="gr1"><draw:g><draw:rect svg:width="40pt" svg:height="20pt" draw:transform="rotate (1.5707963267949) translate (10pt 60pt)"/></draw:g><draw:rect svg:x="100pt" svg:y="30pt" svg:width="50pt" svg:height="10pt"/><draw:rect svg:x="60pt" svg:y="35pt" svg:width="10pt" svg:height="10pt"/></draw:g>x</text:p>"##,
            ..Fixture::default()
        });
        paragraphs(&document.body)[0]
            .runs
            .iter()
            .filter_map(|run| match run {
                DocRun::Shape(s) => Some((
                    s.wrap_mode.clone().unwrap(),
                    [s.dist_top, s.dist_right, s.dist_bottom, s.dist_left].map(f64::round),
                    s.anchor_acquisition
                        .as_ref()
                        .unwrap()
                        .wrap
                        .distances
                        .left_pt
                        .map(f64::round),
                )),
                _ => None,
            })
            .collect::<Vec<_>>()
    };
    let none = || ("none".to_string(), [0.0, 0.0, 0.0, 9.0], Some(9.0));
    // The group's box is 10,20 to 150,60; the first upright member, at
    // 100,30 to 150,40, holds it, with the group's margin.
    assert_eq!(
        read("parallel"),
        [
            none(),
            ("square".into(), [10.0, 0.0, 20.0, 99.0], Some(99.0)),
            none()
        ]
    );
    assert!(read("run-through").iter().all(|member| *member == none()));
    // Around its contour the text runs between them.
    let contour = read(r##"parallel" style:wrap-contour="true"##);
    assert!(contour
        .iter()
        .all(|(mode, distances, _)| mode == "square" && *distances == none().1));
}

#[test]
fn anchored_formulas_keep_their_frame() {
    let math: &[u8] = br#"<math xmlns="http://www.w3.org/1998/Math/MathML"><mtable><mtr><mtd><mi>a</mi></mtd><mtd/></mtr><mtr/></mtable></math>"#;
    let frame = |anchor: &str| {
        format!(
            r##"<draw:frame text:anchor-type="{anchor}" svg:x="30pt" svg:y="40pt" svg:width="60pt" svg:height="20pt"><draw:object xlink:href="./Object 1"/></draw:frame>"##
        )
    };
    let body = format!(
        "<text:p>{}{}x</text:p>",
        frame("as-char"),
        frame(r#"page" text:anchor-page-number="2"#)
    );
    let document = read_fixture(Fixture {
        automatic: r##"<style:style style:name="fr1" style:family="graphic"><style:graphic-properties style:wrap="parallel"/></style:style>"##,
        body: &body.replace("<draw:frame ", r#"<draw:frame draw:style-name="fr1" "#),
        files: &[("Object 1/content.xml", math)],
        ..Fixture::default()
    });
    // In the line: math, with its matrix rows and cells (empty ones too).
    let inline = paragraphs(&document.body)[0]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Math { nodes, .. } => Some(nodes),
            _ => None,
        })
        .expect("inline math");
    let ooxml_common::math::MathNode::Array { rows, .. } = &inline[0] else {
        panic!("a matrix")
    };
    assert_eq!(rows.iter().map(Vec::len).collect::<Vec<_>>(), [2, 0]);
    // Anchored to a page: a positioned, wrapping frame holding the math.
    let story = &document.page_objects[0];
    assert_eq!(story.page, 2);
    let shape = paragraphs(&story.body)[0]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .expect("an anchored frame");
    assert_eq!((shape.anchor_x_pt, shape.anchor_y_pt), (30.0, 40.0));
    assert_eq!((shape.width_pt, shape.height_pt), (60.0, 20.0));
    assert_eq!(shape.wrap_mode.as_deref(), Some("square"));
    assert!(matches!(
        &shape.text_box_content[0],
        TextBoxBlockWire::Body(BodyElement::Paragraph(p))
            if matches!(p.runs[0], DocRun::Math { .. })
    ));
}

#[test]
fn column_redistribution_does_not_overflow() {
    // Authored lengths are unbounded: products past i64 saturate.
    let out = table::redistribute(&[i64::MAX / 2, i64::MAX / 2], i64::MAX);
    assert_eq!(out.len(), 2);
    assert_eq!(table::redistribute(&[100, 300], 800), [200, 600]);
}

#[test]
fn iri_dot_segments_normalize_linearly() {
    let href = format!("{}Pictures/a.png", "./".repeat(200_000));
    assert!(matches!(
        iri::resolve("content.xml", &href),
        Some(iri::Target::Package { path, .. }) if path == "Pictures/a.png"
    ));
}

#[test]
fn page_numbered_anchors_become_page_objects() {
    // §19.758: a page-anchored frame with a physical page belongs to that
    // page, from the body or from a master page's header (LibreOffice moves
    // both to the page); a page anchor without a page number stays with the
    // next paragraph.
    let frame = |page: &str| {
        format!(
            r##"<draw:frame text:anchor-type="page" {page} svg:x="1cm" svg:y="2cm" svg:width="3cm" svg:height="1cm"><draw:text-box><text:p>box</text:p></draw:text-box></draw:frame>"##
        )
    };
    let master = format!(
        r##"<style:header><text:p>Head{}</text:p></style:header>"##,
        frame(r#"text:anchor-page-number="2""#)
    );
    let body = format!(
        "{}{}{}<text:p>text</text:p>",
        frame(r#"text:anchor-page-number="3""#),
        frame(r#"text:anchor-page-number="3""#),
        frame("")
    );
    let document = read_fixture(Fixture {
        master: &master,
        body: &body,
        ..Fixture::default()
    });
    let pages: Vec<(u32, usize)> = document
        .page_objects
        .iter()
        .map(|object| {
            let shapes = paragraphs(&object.body)
                .iter()
                .map(|host| {
                    host.runs
                        .iter()
                        .filter(|run| matches!(run, DocRun::Shape(_)))
                        .count()
                })
                .sum::<usize>();
            (object.page, shapes)
        })
        .collect();
    // One story per drawing.
    assert_eq!(pages, [(2, 1), (3, 1), (3, 1)]);
    // The unnumbered page anchor is carried by the body paragraph.
    let shapes_in_body = paragraphs(&document.body)[0]
        .runs
        .iter()
        .filter(|run| matches!(run, DocRun::Shape(_)))
        .count();
    assert_eq!(shapes_in_body, 1);
    // The header keeps its text but not the page object.
    let header = document.headers.default.as_ref().unwrap();
    let BodyElement::Paragraph(head) = &header.body[0] else {
        panic!()
    };
    assert!(!head.runs.iter().any(|run| matches!(run, DocRun::Shape(_))));
}

#[test]
fn style_anchors_and_groups_keep_their_page() {
    // §20.417-§20.418: the anchor type and page may come from the graphic
    // style; a page-anchored group keeps every member on its page.
    let automatic = r##"<style:style style:name="gp" style:family="graphic"><style:graphic-properties text:anchor-type="page"/></style:style>"##;
    let body = r##"<draw:frame draw:style-name="gp" text:anchor-page-number="3" svg:width="3cm" svg:height="1cm"><draw:text-box><text:p>x</text:p></draw:text-box></draw:frame><draw:g text:anchor-type="page" text:anchor-page-number="2"><draw:rect svg:x="0cm" svg:y="0cm" svg:width="1cm" svg:height="1cm"/><draw:rect svg:x="2cm" svg:y="0cm" svg:width="1cm" svg:height="1cm"/></draw:g><text:p>a</text:p>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Fixture::default()
    });
    let pages: Vec<(u32, usize)> = document
        .page_objects
        .iter()
        .map(|object| (object.page, object.body.len()))
        .collect();
    assert_eq!(pages, [(2, 1), (2, 1), (3, 1)]);
    // The group members take the group's page anchoring.
    for host in document
        .page_objects
        .iter()
        .filter(|object| object.page == 2)
        .flat_map(|object| paragraphs(&object.body))
    {
        let shape = host
            .runs
            .iter()
            .find_map(|run| match run {
                DocRun::Shape(shape) => Some(shape),
                _ => None,
            })
            .unwrap();
        assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("page"));
    }
    assert!(!paragraphs(&document.body)[0]
        .runs
        .iter()
        .any(|run| matches!(run, DocRun::Shape(_))));
}

#[test]
fn page_anchors_past_the_page_bound_are_refused() {
    let body = r##"<draw:frame text:anchor-type="page" text:anchor-page-number="4000000000" svg:width="3cm" svg:height="1cm"><draw:text-box><text:p>x</text:p></draw:text-box></draw:frame><text:p>a</text:p>"##;
    let error = try_read_fixture(Fixture {
        body,
        ..Fixture::default()
    })
    .err()
    .expect("refused");
    assert!(error.contains("page anchor limit"), "{error}");
}

#[test]
fn group_anchors_stop_at_contained_stories() {
    // A text box in a paragraph-anchored group anchors its own content: an
    // as-character frame inside stays inline. An unknown group anchor value
    // is not inherited.
    let body = r##"<text:p><draw:g text:anchor-type="paragraph"><draw:frame svg:x="0cm" svg:y="0cm" svg:width="4cm" svg:height="2cm"><draw:text-box><text:p><draw:frame text:anchor-type="as-char" svg:width="1cm" svg:height="1cm"><draw:text-box><text:p>in</text:p></draw:text-box></draw:frame></text:p></draw:text-box></draw:frame></draw:g><draw:g text:anchor-type="not-an-anchor"><draw:rect svg:width="1cm" svg:height="1cm"/></draw:g>x</text:p>"##;
    let document = read_fixture(Fixture {
        body,
        ..Fixture::default()
    });
    let outer = paragraphs(&document.body)[0]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) if !shape.text_box_content.is_empty() => Some(shape),
            _ => None,
        })
        .unwrap();
    let TextBoxBlockWire::Body(BodyElement::Paragraph(inner)) = &outer.text_box_content[0] else {
        panic!()
    };
    let inner_shape = inner
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .unwrap();
    assert!(inner_shape.inline);
}

#[test]
fn group_members_follow_their_group_not_their_own_page() {
    // The group is the anchored object: a member's own page anchor neither
    // takes it out of the group nor extends the document.
    let body = r##"<text:p><draw:g text:anchor-type="paragraph"><draw:rect text:anchor-type="page" text:anchor-page-number="5" svg:width="1cm" svg:height="1cm"/><draw:rect svg:x="2cm" svg:width="1cm" svg:height="1cm"/></draw:g><draw:g><draw:rect text:anchor-type="page" text:anchor-page-number="5" svg:width="1cm" svg:height="1cm"/></draw:g>x</text:p><draw:g text:anchor-type="page" text:anchor-page-number="2"><draw:rect text:anchor-type="paragraph" svg:width="1cm" svg:height="1cm"/></draw:g><text:p>y</text:p>"##;
    let document = read_fixture(Fixture {
        body,
        ..Fixture::default()
    });
    // Only the page-anchored group is a page object; its member, despite
    // its own paragraph anchor, is positioned on the page like the group.
    assert_eq!(document.page_objects.len(), 1);
    assert_eq!(document.page_objects[0].page, 2);
    let host = paragraphs(&document.page_objects[0].body)[0];
    let shape = host
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .unwrap();
    assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("page"));
}

#[test]
fn page_objects_are_extracted_once_and_nested_groups_keep_the_outer_anchor() {
    // Masters that name each other as next style read the same header for
    // two page styles; its page object is still one. A nested group takes
    // the outermost group's page anchor.
    let masters = r##"<style:master-page style:name="A" style:page-layout-name="pm1" style:next-style-name="B"><style:header><text:p>a<draw:rect text:anchor-type="page" text:anchor-page-number="2" svg:width="1cm" svg:height="1cm"/></text:p></style:header></style:master-page><style:master-page style:name="B" style:page-layout-name="pm1" style:next-style-name="A"><style:header><text:p>b</text:p></style:header></style:master-page>"##;
    let automatic = r##"<style:style style:name="PA" style:family="paragraph" style:master-page-name="A"/><style:style style:name="PB" style:family="paragraph" style:master-page-name="B"/>"##;
    let body = r##"<draw:g text:anchor-type="page" text:anchor-page-number="3"><draw:g text:anchor-type="paragraph"><draw:rect svg:width="1cm" svg:height="1cm"/></draw:g></draw:g><text:p text:style-name="PA">1</text:p><text:p text:style-name="PB">2</text:p><text:p text:style-name="PA">3</text:p>"##;
    let document = read_fixture(Fixture {
        masters,
        automatic,
        body,
        ..Fixture::default()
    });
    let pages: Vec<u32> = document
        .page_objects
        .iter()
        .map(|object| object.page)
        .collect();
    assert_eq!(pages, [2, 3]);
    let host = paragraphs(&document.page_objects[1].body)[0];
    let shape = host
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Shape(shape) => Some(shape),
            _ => None,
        })
        .unwrap();
    assert_eq!(shape.anchor_y_relative_from.as_deref(), Some("page"));
}

#[test]
fn gives_a_mark_that_begins_a_paragraph_a_dotted_circle() {
    // LibreOffice 26.8 draws U+25CC under a mark only at the paragraph start
    // (odt_marks controls); after a space, tab, line break or other
    // character the mark keeps that character as its base.
    let automatic = r##"<style:style style:name="B" style:family="text"><style:text-properties fo:font-weight="bold"/></style:style>"##;
    let document = read_fixture(Fixture {
        automatic,
        body: concat!(
            "<text:p>\u{301} Z</text:p>",
            "<text:p>\u{301}\u{308}Z</text:p>",
            "<text:p><text:span text:style-name=\"B\"/><text:span text:style-name=\"B\">\u{5B4}Z</text:span></text:p>",
            "<text:p>a \u{301}Z<text:tab/>\u{301}<text:line-break/>\u{301}Z</text:p>",
            "<text:p>a\u{301}Z</text:p>",
            "<text:p>\u{200D}\u{301}Z</text:p>",
        ),
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    let text = |i: usize| -> String {
        text_runs(p[i])
            .iter()
            .map(|run| run.text.as_str())
            .collect()
    };
    assert_eq!(text(0), "\u{25CC}\u{301} Z");
    assert_eq!(text(1), "\u{25CC}\u{301}\u{308}Z");
    assert_eq!(text(2), "\u{25CC}\u{5B4}Z");
    assert!(!text(3).contains('\u{25CC}'));
    assert_eq!(text(4), "a\u{301}Z");
    assert_eq!(text(5), "\u{200D}\u{301}Z");
}

#[test]
fn lays_lines_out_as_libreoffice_does() {
    let automatic = r##"<style:style style:name="Q" style:family="paragraph"><style:paragraph-properties fo:line-height="80%"/></style:style><style:style style:name="P" style:family="paragraph"><style:paragraph-properties fo:line-height="200%"/></style:style>"##;
    let document = read_fixture(Fixture {
        automatic,
        body: r##"<text:p text:style-name="Q">a</text:p><text:p text:style-name="P">b</text:p>"##,
        ..Fixture::default()
    });
    let settings = document.settings.as_ref().unwrap();
    assert!(settings.libre_office_line_boxes && settings.plain_font_line_boxes);
    assert!(!settings.libre_office_ms_word_grid_metrics);
    // No settings.xml: AddExternalLeading keeps its default (on).
    assert!(!settings.libre_office_no_external_leading);
    let p = paragraphs(&document.body);
    // A proportional line below 100% is placed as a fixed line.
    assert!(p[0].line_extra_above);
    assert!(!p[1].line_extra_above);
}

#[test]
fn a_drop_cap_takes_the_source_mark_before_its_dotted_circle() {
    let automatic = r##"<style:style style:name="D" style:family="paragraph"><style:paragraph-properties><style:drop-cap style:lines="2" style:length="1"/></style:paragraph-properties></style:style>"##;
    let document = read_fixture(Fixture {
        automatic,
        body: "<text:p text:style-name=\"D\">\u{301}bc</text:p>",
        ..Fixture::default()
    });
    let p = paragraphs(&document.body);
    let text = |i: usize| -> String {
        text_runs(p[i])
            .iter()
            .map(|run| run.text.as_str())
            .collect()
    };
    assert_eq!(p.len(), 2);
    assert_eq!(text(0), "\u{25CC}\u{301}");
    assert_eq!(text(1), "bc");
}

#[test]
fn reads_the_libreoffice_line_settings() {
    // An item missing from a present configuration set reads as false.
    let settings = br##"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:ooo="http://openoffice.org/2004/office"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="MsWordCompGridMetrics" config:type="boolean">true</config:config-item></config:config-item-set></office:settings></office:document-settings>"##;
    let document = read_fixture(Fixture {
        body: "<text:p>a</text:p>",
        files: &[("settings.xml", settings)],
        ..Fixture::default()
    });
    let s = document.settings.as_ref().unwrap();
    assert!(s.libre_office_ms_word_grid_metrics && s.libre_office_no_external_leading);
}

#[test]
fn an_oversized_class_language_is_not_copied_into_inheriting_runs() {
    // The renderer admits at most 64 UTF-16 units as a Canvas language; a
    // longer RFC tag names none there and becomes the empty "names none"
    // fact instead of a copy per run. The regional axes are unchanged.
    let read = |tag: &str| {
        let style = format!(
            r#"<style:style style:name="T" style:family="text"><style:text-properties style:rfc-language-tag="{tag}" fo:language="fr" fo:country="FR"/></style:style>"#
        );
        let body = "<text:p><text:span text:style-name=\"T\">a</text:span></text:p>".repeat(40);
        read_fixture(Fixture {
            automatic: &style,
            body: &body,
            ..Fixture::default()
        })
    };
    let oversized = read(&format!("en-{}", "a".repeat(200)));
    let bounded_tag = format!("en-{}", "a".repeat(61));
    let bounded = read(&bounded_tag);
    let facts = |document: &_| -> Vec<(Option<String>, [Option<String>; 3])> {
        paragraphs(document)
            .into_iter()
            .flat_map(text_runs)
            .map(|run| {
                (
                    run.lang_script_class.clone(),
                    [
                        run.lang.clone(),
                        run.lang_east_asia.clone(),
                        run.lang_bidi.clone(),
                    ],
                )
            })
            .collect()
    };
    let oversized = facts(&oversized.body);
    let bounded = facts(&bounded.body);
    assert_eq!(oversized.len(), 40);
    for ((fact, axes), (kept, kept_axes)) in oversized.iter().zip(&bounded) {
        assert_eq!(fact.as_deref(), Some(""));
        assert_eq!(kept.as_deref(), Some(bounded_tag.as_str()));
        assert_eq!(axes, kept_axes);
    }
}

#[test]
fn an_oversized_class_language_is_bounded_before_items_copy_it() {
    // Page fields after non-Latin text and ruby bases each take a class
    // language other than their position's (§20.358). An oversized tag is
    // bounded where it is resolved, so those items copy only the empty
    // "names none" tag, never the inherited value per item.
    let tag = format!("en-{}", "a".repeat(200));
    let style = format!(
        r#"<style:style style:name="T" style:family="text"><style:text-properties style:rfc-language-tag="{tag}" fo:language="fr" fo:country="FR" style:rfc-language-tag-asian="{tag}" style:language-asian="zh" style:country-asian="CN"/></style:style>"#
    );
    let item = "\u{5B57}<text:page-number>1</text:page-number><text:ruby><text:ruby-base>a</text:ruby-base><text:ruby-text>r</text:ruby-text></text:ruby>";
    let body = format!(
        "<text:p><text:span text:style-name=\"T\">{}</text:span></text:p>",
        item.repeat(200)
    );
    let before = text::CLASS_LANGUAGE_BYTES.with(|bytes| bytes.get());
    let document = read_fixture(Fixture {
        automatic: &style,
        body: &body,
        ..Fixture::default()
    });
    let copied = text::CLASS_LANGUAGE_BYTES.with(|bytes| bytes.get()) - before;
    assert_eq!(copied, 0);
    let facts: Vec<Option<&str>> = paragraphs(&document.body)[0]
        .runs
        .iter()
        .filter_map(|run| match run {
            DocRun::Field(field) => Some(field.lang_script_class.as_deref()),
            DocRun::Text(text) => Some(text.lang_script_class.as_deref()),
            _ => None,
        })
        .collect();
    assert!(facts.len() >= 400);
    assert!(facts.iter().all(|fact| *fact == Some("")));
    // The regional inputs are unchanged.
    let run = text_runs(paragraphs(&document.body)[0])
        .into_iter()
        .next()
        .unwrap();
    assert_eq!(run.lang_east_asia.as_deref(), Some("zh-CN"));
}

#[test]
fn an_oversized_language_component_bounds_the_class_language_tag() {
    // The language/script/country components are measured before the Canvas
    // tag is built: an inherited 1,024-byte fo:script names no Canvas
    // language, while regional inputs within the limit are unchanged.
    let class_language = |attributes: &str| {
        let style = format!(
            r#"<style:style style:name="T" style:family="text"><style:text-properties {attributes}/></style:style>"#
        );
        let document = read_fixture(Fixture {
            automatic: &style,
            body: "<text:p><text:span text:style-name=\"T\">a</text:span></text:p>",
            ..Fixture::default()
        });
        text_runs(paragraphs(&document.body)[0])
            .into_iter()
            .next()
            .unwrap()
            .lang_script_class
            .clone()
    };
    let script = "a".repeat(1024);
    assert_eq!(
        class_language(&format!(r#"fo:language="en" fo:script="{script}""#)).as_deref(),
        Some("")
    );
    assert_eq!(
        class_language(r#"fo:language="en" fo:script="latn" fo:country="us""#).as_deref(),
        Some("en-Latn-US")
    );
    // The western regional value is bounded too: an inherited oversized
    // fo:country is not copied into the runs' `lang`.
    let western = |attributes: &str| {
        let style = format!(
            r#"<style:style style:name="T" style:family="text"><style:text-properties {attributes}/></style:style>"#
        );
        let document = read_fixture(Fixture {
            automatic: &style,
            body: "<text:p><text:span text:style-name=\"T\">a</text:span><text:span text:style-name=\"T\">b</text:span></text:p>",
            ..Fixture::default()
        });
        text_runs(paragraphs(&document.body)[0])
            .into_iter()
            .map(|run| run.lang.clone())
            .collect::<Vec<_>>()
    };
    let country = "x".repeat(1024);
    let oversized = western(&format!(r#"fo:language="en" fo:country="{country}""#));
    assert!(!oversized.is_empty());
    assert!(oversized.iter().all(Option::is_none));
    assert!(western(r#"fo:language="en" fo:country="us""#)
        .iter()
        .all(|lang| lang.as_deref() == Some("en-US")));
}

#[test]
fn oversized_regional_languages_are_not_copied_to_paragraph_marks_and_fields() {
    // An Asian language with a 1,024-byte country cannot match a regional
    // font list: the paragraph marks and the field must not each retain it.
    let country = "x".repeat(1024);
    let style = format!(
        r#"<style:style style:name="P" style:family="paragraph"><style:text-properties style:language-asian="ja" style:country-asian="{country}" style:language-complex="ar" style:country-complex="{country}"/></style:style><style:style style:name="Ok" style:family="paragraph"><style:text-properties style:language-asian="ja" style:country-asian="JP"/></style:style>"#
    );
    let body = format!(
        "{}<text:p text:style-name=\"P\"><text:page-number>1</text:page-number></text:p><text:p text:style-name=\"Ok\"><text:page-number>1</text:page-number></text:p>",
        "<text:p text:style-name=\"P\"/>".repeat(32)
    );
    let document = read_fixture(Fixture {
        automatic: &style,
        body: &body,
        ..Fixture::default()
    });
    let paragraphs = paragraphs(&document.body);
    for paragraph in &paragraphs[..33] {
        let facts = paragraph.paragraph_mark_font_facts.as_ref().unwrap();
        assert_eq!(facts.lang_east_asia, None);
        assert_eq!(facts.lang_bidi, None);
    }
    for run in &paragraphs[32].runs {
        if let DocRun::Field(field) = run {
            assert_eq!(field.lang_east_asia, None);
            assert_eq!(field.lang_bidi, None);
        }
    }
    // Valid regional inputs are unchanged.
    let ok = paragraphs[33].paragraph_mark_font_facts.as_ref().unwrap();
    assert_eq!(ok.lang_east_asia.as_deref(), Some("ja-JP"));
    let field = paragraphs[33]
        .runs
        .iter()
        .find_map(|run| match run {
            DocRun::Field(field) => Some(field),
            _ => None,
        })
        .unwrap();
    assert_eq!(field.lang_east_asia.as_deref(), Some("ja-JP"));
}

#[test]
fn padded_oversized_rfc_tag_is_normalized_once_not_per_resolution() {
    let tag = format!("{}ja-JP{}", " ".repeat(400), " ".repeat(400));
    let style = format!(
        r#"<style:style style:name="P" style:family="paragraph"><style:text-properties style:rfc-language-tag-asian="{tag}"/></style:style>"#
    );
    let body = "<text:p text:style-name=\"P\">x</text:p>".repeat(64);
    let before = crate::style::RFC_TAG_NORMALIZATIONS.with(|count| count.get());
    let document = read_fixture(Fixture {
        automatic: &style,
        body: &body,
        ..Fixture::default()
    });
    let normalized = crate::style::RFC_TAG_NORMALIZATIONS.with(|count| count.get()) - before;
    // One style, one normalization, however many paragraphs inherit it.
    assert!((1..=2).contains(&normalized), "{normalized}");
    let paragraphs = paragraphs(&document.body);
    assert_eq!(paragraphs.len(), 64);
}

#[test]
fn a_list_label_of_several_classes_naming_different_languages_carries_none() {
    // ODF 1.3 Part 3 §20.358 Table 22: the label is one run with one font and
    // placement, so per-range languages are not represented. A label whose
    // characters fall in classes naming different languages carries no class
    // language (the empty "names none" fact); one class (digits are Latin)
    // or classes naming one language keep that language.
    let label_language = |prefix: &str, format: &str, suffix: &str, latin: &str, asian: &str| {
        let styles = format!(
            r##"<text:list-style style:name="L"><text:list-level-style-number text:level="1" style:num-prefix="{prefix}" style:num-suffix="{suffix}" style:num-format="{format}"><style:text-properties {latin} {asian}/></text:list-level-style-number></text:list-style>"##
        );
        let document = read_fixture(Fixture {
            styles: &styles,
            body: r##"<text:list text:style-name="L"><text:list-item><text:p>x</text:p></text:list-item></text:list>"##,
            ..Fixture::default()
        });
        let runs = text_runs(paragraphs(&document.body)[0]);
        let label = runs[0];
        assert!(label.list_label.is_some());
        label.lang_script_class.clone()
    };
    let ja = r#"style:language-asian="ja" style:country-asian="JP""#;
    let sr = r#"fo:language="sr" fo:country="RS""#;
    // Mixed Asian and Latin with different languages: none (`項1г`; the
    // digit and the Cyrillic letter are Latin, Table 22).
    assert_eq!(label_language("項", "1", "г", sr, ja).as_deref(), Some(""));
    // One Asian class (`第一項`).
    assert_eq!(
        label_language("第", "一, 二, 三, ...", "項", sr, ja).as_deref(),
        Some("ja-JP")
    );
    // Latin only (the digit and the suffix are Latin).
    assert_eq!(
        label_language("", "1", ".", sr, ja).as_deref(),
        Some("sr-RS")
    );
    // Different classes naming one language (case-insensitively) keep it.
    assert_eq!(
        label_language("項", "1", "г", r#"fo:language="JA" fo:country="jp""#, ja).as_deref(),
        Some("ja-JP")
    );
}

#[test]
fn a_double_cell_border_keeps_its_total_width() {
    // ODF states the whole border (§20.183, or the sum of §20.185); the model
    // states one line of it, and the layout reserves three of them.
    let automatic = r##"<style:style style:name="A" style:family="table-cell"><style:table-cell-properties fo:border="3pt double #000000" style:border-line-width="0.75pt 0.75pt 1.5pt"/></style:style><style:style style:name="B" style:family="table-cell"><style:table-cell-properties fo:border="2.25pt double #000000"/></style:style><style:style style:name="C" style:family="table-cell"><style:table-cell-properties fo:border="1.5pt solid #000000"/></style:style>"##;
    let body = r##"<table:table><table:table-column/><table:table-row><table:table-cell table:style-name="A"><text:p>a</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell table:style-name="C"><text:p>c</text:p></table:table-cell></table:table-row><table:table-row><table:table-cell table:style-name="B"><text:p>b</text:p></table:table-cell></table:table-row></table:table>"##;
    let document = read_fixture(Fixture {
        automatic,
        body,
        ..Default::default()
    });
    let BodyElement::Table(table) = &document.body[0] else {
        panic!("a table")
    };
    let top = |row: usize| {
        let border = table.rows[row].cells[0].borders.top.as_ref().unwrap();
        (
            border.style.as_str(),
            (border.width * 100.0).round() / 100.0,
        )
    };
    assert_eq!(top(0), ("double", 1.0));
    // The edge between two rows takes the wider whole border: 3pt double over
    // 1.5pt single, 2.25pt double over 1.5pt single.
    assert_eq!(top(1), ("double", 1.0));
    assert_eq!(top(2), ("double", 0.75));
}

/// "before", then "anchor" with a 200pt wide frame that may break between
/// pages: its attributes, its graphic properties and its content.
fn read_breaking_frame(attributes: &str, graphic: &str, content: &str) -> Document {
    let automatic = format!(
        r##"<style:style style:name="T" style:family="table"><style:table-properties style:width="100pt" table:align="center"/></style:style><style:style style:name="B" style:family="paragraph"><style:paragraph-properties fo:break-before="page"/></style:style><style:style style:name="fr" style:family="graphic"><style:graphic-properties {graphic}/></style:style>"##
    );
    let body = format!(
        r##"<text:p>before</text:p><text:p text:style-name="B"><draw:frame draw:style-name="fr" text:anchor-type="paragraph" svg:width="200pt" loext:may-break-between-pages="true" {attributes}><draw:text-box fo:min-height="0cm">{content}</draw:text-box></draw:frame>anchor</text:p>"##
    );
    read_fixture(Fixture {
        automatic: &automatic,
        body: &body,
        ..Fixture::default()
    })
}

const FRAME_TABLE: &str = r##"<table:table table:style-name="T"><table:table-column/><table:table-row><table:table-cell><text:p>cell</text:p></table:table-cell></table:table-row></table:table>"##;

fn floating_table(document: &Document) -> &DocTable {
    document
        .body
        .iter()
        .find_map(|element| match element {
            BodyElement::Table(table) => Some(&**table),
            _ => None,
        })
        .expect("a table")
}

#[test]
fn a_breaking_frame_of_a_table_is_a_floating_table() {
    let document = read_breaking_frame(
        r##"svg:x="30pt" svg:y="40pt""##,
        r##"fo:margin-left="1pt" fo:margin-right="2pt" fo:margin-top="3pt" fo:margin-bottom="4pt" fo:padding="0pt" fo:border="none" style:wrap="parallel" style:horizontal-pos="from-left" style:horizontal-rel="page-content" style:vertical-pos="from-top" style:vertical-rel="page" loext:allow-overlap="false""##,
        FRAME_TABLE,
    );
    // The break of the anchor paragraph comes first, then the table.
    let kinds: Vec<&str> = document
        .body
        .iter()
        .map(|element| match element {
            BodyElement::Paragraph(_) => "p",
            BodyElement::Table(_) => "t",
            BodyElement::PageBreak { .. } => "break",
            _ => "other",
        })
        .collect();
    assert_eq!(kinds[..4], ["p", "break", "t", "p"]);
    // As the property, which a page that starts there satisfies.
    assert!(document.body.iter().any(|element| matches!(
        element,
        BodyElement::PageBreak {
            page_break_before: Some(true),
            ..
        }
    )));
    assert_eq!(text_runs(paragraphs(&document.body)[1])[0].text, "anchor");
    let table = floating_table(&document);
    let place = table.tblp_pr.as_ref().expect("a position");
    assert_eq!(
        [
            place.left_from_text,
            place.right_from_text,
            place.top_from_text,
            place.bottom_from_text
        ],
        // Text wraps around the frame, 50pt wider than its table on each side.
        [51.0, 52.0, 3.0, 4.0]
    );
    assert_eq!(place.horz_anchor, "margin");
    assert_eq!(place.vert_anchor, "page");
    // The table is centred in the frame, 50pt from its left edge.
    assert_eq!((place.tblp_x, place.tblp_y), (80.0, 40.0));
    assert_eq!(place.tblp_x_spec, None);
    assert_eq!(table.overlap.as_deref(), Some("never"));
    assert!(!table.table_layout.ordinary_flow);
}

#[test]
fn a_breaking_frame_is_off_the_page_grid() {
    fn snaps(table: &DocTable) -> Vec<Option<bool>> {
        let cells = table.rows.iter().flat_map(|row| &row.cells);
        cells
            .flat_map(|cell| &cell.content)
            .flat_map(|element| match element {
                CellElement::Paragraph(p) => vec![p.snap_to_grid],
                CellElement::Table(nested) => snaps(nested),
            })
            .collect()
    }
    let nested = format!(
        r##"<table:table><table:table-column/><table:table-row><table:table-cell><text:p/>{FRAME_TABLE}</table:table-cell></table:table-row></table:table>"##
    );
    // A table alone, one with a table in it, and text, which is read as a
    // table of one cell.
    for content in [FRAME_TABLE, &nested, "<text:p>a</text:p>"] {
        let document = read_breaking_frame("", r##"fo:padding="0pt" fo:border="none""##, content);
        let snaps = snaps(floating_table(&document));
        assert!(
            !snaps.is_empty() && snaps.iter().all(|snap| *snap == Some(false)),
            "{snaps:?}"
        );
    }
    // A table of the body follows the grid.
    let document = read_fixture(Fixture {
        body: FRAME_TABLE,
        ..Fixture::default()
    });
    assert_eq!(snaps(floating_table(&document)), [None]);
}

#[test]
fn a_breaking_frame_with_text_on_one_side_leaves_the_other_no_room() {
    let document = read_breaking_frame(
        r##"svg:y="0pt""##,
        r##"style:wrap="left" style:horizontal-pos="center" style:horizontal-rel="page" style:vertical-pos="from-top" style:vertical-rel="paragraph""##,
        FRAME_TABLE,
    );
    let place = floating_table(&document).tblp_pr.as_ref().unwrap();
    assert_eq!(place.tblp_x_spec.as_deref(), Some("center"));
    assert_eq!(place.horz_anchor, "page");
    assert_eq!(place.vert_anchor, "text");
    // The room the frame leaves beside its table.
    assert_eq!(place.left_from_text, 50.0);
    assert!(place.right_from_text > 500.0);
}

#[test]
fn a_breaking_frame_of_other_content_is_a_floating_table_of_one_cell() {
    let content = format!("<text:p>one</text:p>{FRAME_TABLE}<text:p>two</text:p>");
    let document = read_breaking_frame(
        r##"svg:x="0pt" svg:y="0pt""##,
        r##"fo:padding="5pt" fo:border="2pt solid #ff0000" draw:fill="solid" draw:fill-color="#ffff99""##,
        &content,
    );
    let table = floating_table(&document);
    assert!(table.tblp_pr.is_some());
    assert_eq!((table.rows.len(), table.rows[0].cells.len()), (1, 1));
    let cell = &table.rows[0].cells[0];
    let texts: Vec<bool> = cell
        .content
        .iter()
        .map(|element| matches!(element, CellElement::Table(_)))
        .collect();
    assert_eq!(texts[..3], [false, true, false]);
    assert_eq!(cell.margin_left, Some(5.0));
    assert_eq!(cell.background.as_deref(), Some("ffff99"));
    assert_eq!(cell.borders.top.as_ref().unwrap().width, 2.0);
}

/// The page is 595.3pt wide with margins of 56.7pt.
#[test]
fn a_breaking_frame_in_a_page_margin_is_placed_from_the_page() {
    let place = |attributes: &str, graphic: &str| {
        let document = read_breaking_frame(attributes, graphic, FRAME_TABLE);
        let place = floating_table(&document).tblp_pr.clone().unwrap();
        assert_eq!(place.horz_anchor, "page");
        assert_eq!(place.tblp_x_spec, None);
        // The table is 50pt from the left edge of its frame.
        place.tblp_x - 50.0
    };
    let geometry = read_breaking_frame("", "", FRAME_TABLE).section;
    let (width, right) = (geometry.page_width, geometry.margin_right);
    let near = |a: f64, b: f64| assert!((a - b).abs() < 0.01, "{a} {b}");
    near(
        place(
            r##"svg:x="5pt""##,
            r##"style:wrap="parallel" style:horizontal-pos="from-left" style:horizontal-rel="page-start-margin""##,
        ),
        5.0,
    );
    near(
        place(
            r##"svg:x="5pt""##,
            r##"style:wrap="parallel" style:horizontal-pos="from-left" style:horizontal-rel="page-end-margin""##,
        ),
        width - right + 5.0,
    );
    near(
        place(
            "",
            r##"style:wrap="parallel" style:horizontal-pos="right" style:horizontal-rel="page-end-margin""##,
        ),
        width - 200.0,
    );
}

/// A frame is placed from the end of the margin above its paragraph, but not
/// below the top margin of that paragraph: 36pt here, of a gap of 50pt or, where
/// the margins add, 86pt.
#[test]
fn a_breaking_frame_is_placed_below_the_margin_above_it() {
    let automatic = r##"<style:style style:name="A" style:family="paragraph"><style:paragraph-properties fo:margin-bottom="36pt"/></style:style><style:style style:name="B" style:family="paragraph"><style:paragraph-properties fo:margin-top="50pt"/></style:style>"##;
    let spaces = |frame: &str| {
        let body = format!(
            r##"<text:p text:style-name="A">before</text:p><text:p text:style-name="B">{frame}anchor</text:p>"##
        );
        let document = read_fixture(Fixture {
            automatic,
            body: &body,
            ..Fixture::default()
        });
        let paragraphs = paragraphs(&document.body);
        (paragraphs[0].space_after, paragraphs[1].space_before)
    };
    let frame = format!(
        r##"<draw:frame text:anchor-type="paragraph" svg:width="200pt" loext:may-break-between-pages="true"><draw:text-box>{FRAME_TABLE}</draw:text-box></draw:frame>"##
    );
    let gap = spaces("").1;
    assert_eq!(spaces(""), (0.0, gap));
    // The gap is split, so the anchor paragraph stays where it was.
    assert!(gap > 36.0);
    assert_eq!(spaces(&frame), (36.0, gap - 36.0));
}

/// LibreOffice aligns the frame, and the table lies where it does within it:
/// here 50pt from the left edge of a frame of 200pt.
#[test]
fn a_breaking_frame_wider_than_its_table_is_aligned_itself() {
    let place = |position: &str, relative: &str| {
        let graphic = format!(
            r##"style:wrap="parallel" style:horizontal-pos="{position}" style:horizontal-rel="{relative}""##
        );
        let document = read_breaking_frame("", &graphic, FRAME_TABLE);
        let place = floating_table(&document).tblp_pr.clone().unwrap();
        (place.horz_anchor, place.tblp_x_spec, place.tblp_x.round())
    };
    let section = read_breaking_frame("", "", FRAME_TABLE).section;
    let text = section.page_width - section.margin_left - section.margin_right;
    for (relative, anchor, extent) in [
        ("page", "page", section.page_width),
        ("page-content", "margin", text),
        ("paragraph", "text", text),
    ] {
        let expected = (anchor.to_string(), None, (extent - 150.0).round());
        assert_eq!(place("right", relative), expected);
        // The middle of the table is that of the frame.
        assert_eq!(place("center", relative).1.as_deref(), Some("center"));
    }
}

/// The text of a frame in a section of columns is its column: the columns have
/// one width, or the frame keeps the alignment.
#[test]
fn a_breaking_frame_in_columns_is_aligned_in_its_column() {
    let place = |widths: [u32; 2]| {
        let automatic = format!(
            r##"<style:style style:name="T" style:family="table"><style:table-properties style:width="80pt" table:align="left"/></style:style><style:style style:name="fr" style:family="graphic"><style:graphic-properties style:wrap="parallel" style:horizontal-pos="right" style:horizontal-rel="paragraph"/></style:style><style:style style:name="S" style:family="section"><style:section-properties><style:columns fo:column-count="2"><style:column style:rel-width="{}*" fo:end-indent="10pt"/><style:column style:rel-width="{}*" fo:start-indent="10pt"/></style:columns></style:section-properties></style:style>"##,
            widths[0], widths[1]
        );
        let body = format!(
            r##"<text:section text:name="s" text:style-name="S"><text:p><draw:frame draw:style-name="fr" text:anchor-type="paragraph" svg:width="100pt" loext:may-break-between-pages="true"><draw:text-box>{FRAME_TABLE}</draw:text-box></draw:frame>anchor</text:p></text:section>"##
        );
        let document = read_fixture(Fixture {
            automatic: &automatic,
            body: &body,
            ..Fixture::default()
        });
        let place = floating_table(&document).tblp_pr.clone().unwrap();
        (place.horz_anchor, place.tblp_x_spec, place.tblp_x)
    };
    let section = read_breaking_frame("", "", FRAME_TABLE).section;
    let text = section.page_width - section.margin_left - section.margin_right;
    let (anchor, spec, x) = place([1, 1]);
    assert_eq!((anchor.as_str(), spec), ("text", None));
    assert!((x - (text / 2.0 - 10.0 - 100.0)).abs() < 0.01);
    assert_eq!(place([1, 2]).1.as_deref(), Some("right"));
}

#[test]
fn a_breaking_frame_that_text_runs_through_stays_a_shape() {
    let document = read_breaking_frame("", r##"style:wrap="run-through""##, FRAME_TABLE);
    assert!(paragraphs(&document.body)[1]
        .runs
        .iter()
        .any(|run| matches!(run, DocRun::Shape(_))));
}

/// LibreOffice breaks no frame of a header, and moves one of a table cell
/// whole with its row.
#[test]
fn a_breaking_frame_outside_the_body_text_stays_a_shape() {
    let frame = format!(
        r##"<text:p><draw:frame text:anchor-type="paragraph" svg:width="200pt" loext:may-break-between-pages="true"><draw:text-box>{FRAME_TABLE}</draw:text-box></draw:frame>x</text:p>"##
    );
    let body = format!(
        "<table:table><table:table-column/><table:table-row><table:table-cell>{frame}</table:table-cell></table:table-row></table:table>"
    );
    let document = read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    });
    let CellElement::Paragraph(paragraph) = &floating_table(&document).rows[0].cells[0].content[0]
    else {
        panic!("a paragraph")
    };
    assert!(paragraph
        .runs
        .iter()
        .any(|run| matches!(run, DocRun::Shape(_))));
}

/// settings.xml with one LibreOffice layout item.
fn settings_item(name: &str, value: bool) -> String {
    format!(
        r##"<office:document-settings xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:config="urn:oasis:names:tc:opendocument:xmlns:config:1.0" xmlns:ooo="http://openoffice.org/2004/office"><office:settings><config:config-item-set config:name="ooo:configuration-settings"><config:config-item config:name="{name}" config:type="boolean">{value}</config:config-item></config:config-item-set></office:settings></office:document-settings>"##
    )
}

#[test]
fn an_empty_line_on_a_grid_of_an_imported_document_is_asian() {
    let automatic = r##"<style:style style:name="E" style:family="paragraph"><style:text-properties style:font-name="Latin" style:font-name-asian="Asian" fo:font-size="18pt" style:font-size-asian="20pt"/></style:style>"##;
    let grid = r##" style:layout-grid-mode="line" style:layout-grid-base-height="20pt""##;
    let mark = |page: &str, item: bool| {
        let settings = settings_item("ApplyParagraphMarkFormatToEmptyLineAtEndOfParagraph", item);
        let document = read_fixture(Fixture {
            automatic,
            page,
            body: r##"<text:p text:style-name="E"/><text:p text:style-name="E">a</text:p>"##,
            files: &[("settings.xml", settings.as_bytes())],
            ..Fixture::default()
        });
        let p = paragraphs(&document.body);
        let facts = |i: usize| {
            let facts = p[i].paragraph_mark_font_facts.as_ref().unwrap();
            assert_eq!(p[i].default_font_size, facts.font_size);
            assert_eq!(p[i].default_font_family, facts.font_family);
            (facts.font_family.clone().unwrap(), facts.font_size.unwrap())
        };
        // Text after all: the mark stays Latin.
        assert_eq!(facts(1), ("Latin".into(), 18.0));
        facts(0)
    };
    assert_eq!(mark(grid, true), ("Asian".into(), 20.0));
    assert_eq!(mark(grid, false), ("Latin".into(), 18.0));
    assert_eq!(mark("", true), ("Latin".into(), 18.0));
}

#[test]
fn a_page_grid_reaches_table_lines_unless_the_settings_say_no() {
    let read = |files: &[(&str, &[u8])]| {
        read_fixture(Fixture {
            body: "<text:p>a</text:p>",
            files,
            ..Fixture::default()
        })
        .settings
        .unwrap()
        .adjust_line_height_in_table
    };
    assert_eq!(read(&[]), Some(true));
    for (name, value, expected) in [
        ("MsWordCompGridMetrics", true, true),
        ("AdjustTableLineHeightsToGridHeight", true, true),
        ("AdjustTableLineHeightsToGridHeight", false, false),
    ] {
        let settings = settings_item(name, value);
        assert_eq!(
            read(&[("settings.xml", settings.as_bytes())]),
            Some(expected)
        );
    }
}

/// The shape written as `geometry` in a 100 pt square, turned as authored.
fn custom_shape(transform: &str, geometry: &str) -> docx_model::ShapeRun {
    let body = format!(
        r##"<text:p><draw:custom-shape text:anchor-type="paragraph" svg:width="100pt" svg:height="100pt" {transform}>{geometry}</draw:custom-shape>x</text:p>"##
    );
    let document = read_fixture(Fixture {
        body: &body,
        ..Fixture::default()
    });
    only_shape(&document).clone()
}

#[test]
fn an_as_character_group_is_one_object_in_its_line() {
    let read = |members: &str| {
        let body = format!(
            r##"<text:p>a<draw:g text:anchor-type="as-char">{members}</draw:g>b</text:p>"##
        );
        read_fixture(Fixture {
            body: &body,
            ..Fixture::default()
        })
    };
    let document = read(
        r##"<draw:rect svg:x="30pt" svg:y="40pt" svg:width="80pt" svg:height="20pt"><text:p>one</text:p></draw:rect><draw:g><draw:rect svg:x="120pt" svg:y="30pt" svg:width="10pt" svg:height="50pt"/></draw:g>"##,
    );
    // The group stands between the text runs around it, as one object of the
    // size of its members' common box.
    let runs = &paragraphs(&document.body)[0].runs;
    assert!(
        matches!(
            runs.as_slice(),
            [DocRun::Text(_), DocRun::Shape(_), DocRun::Text(_)]
        ),
        "{runs:?}"
    );
    let group = only_shape(&document);
    assert!(group.inline);
    assert_eq!((group.width_pt, group.height_pt), (100.0, 50.0));
    let TextBoxBlockWire::Body(BodyElement::Paragraph(content)) = &group.text_box_content[0] else {
        panic!("a paragraph");
    };
    let members: Vec<_> = content
        .runs
        .iter()
        .map(|run| match run {
            DocRun::Shape(shape) => {
                assert!(!shape.inline && shape.anchor_x_from_margin && shape.anchor_y_from_para);
                (shape.anchor_x_pt, shape.anchor_y_pt, shape.width_pt)
            }
            other => panic!("{other:?}"),
        })
        .collect();
    assert_eq!(members, [(0.0, 10.0, 80.0), (90.0, 0.0, 10.0)]);

    // A quarter turn swaps the sides of the box that a member takes.
    let document = read(
        r##"<draw:rect svg:width="80pt" svg:height="20pt" draw:transform="rotate(1.5707963) translate(0pt 80pt)"/>"##,
    );
    let group = only_shape(&document);
    assert!((group.width_pt - 20.0).abs() < 0.01 && (group.height_pt - 80.0).abs() < 0.01);

    // A group of nothing takes no room.
    let document = read("");
    let runs = &paragraphs(&document.body)[0].runs;
    assert!(runs.iter().all(|run| matches!(run, DocRun::Text(_))));
}

#[test]
fn a_mirror_reverses_the_turn_of_a_custom_shape() {
    let turn = r##"draw:transform="rotate(-0.5235988) translate(10pt 10pt)""##;
    for (mirror, degrees) in [
        ("", 30.0),
        (r#"draw:mirror-horizontal="true""#, 330.0),
        (r#"draw:mirror-vertical="true""#, 330.0),
        (
            r#"draw:mirror-horizontal="true" draw:mirror-vertical="true""#,
            30.0,
        ),
    ] {
        let shape = custom_shape(
            turn,
            &format!(
                r##"<draw:enhanced-geometry svg:viewBox="0 0 10 10" {mirror} draw:enhanced-path="M 0 0 L 10 0 Z N"/>"##
            ),
        );
        let turned = shape.rotation.rem_euclid(360.0);
        assert!((turned - degrees).abs() < 0.01, "{mirror}: {turned}");
    }
}

#[test]
fn the_sub_paths_of_a_set_are_filled_together() {
    let square = "M 0 0 L 10 0 10 10 0 10 Z M 2 2 L 8 2 8 8 2 8 Z N";
    let shape = custom_shape(
        "",
        &format!(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 10 10" draw:enhanced-path="{square} H M 0 0 L 9 9 N I M 0 0 L 9 9 N J M 0 0 L 9 9 N K M 0 0 L 9 9 N H F M 0 0 L 9 9 N"/>"##
        ),
    );
    let paints: Vec<_> = shape
        .subpath_paint
        .iter()
        .map(|paint| (paint.fill_rule.as_deref(), paint.fill.as_deref()))
        .collect();
    let set = Some("evenodd");
    assert_eq!(shape.subpaths.len(), 6);
    assert_eq!(
        paints,
        [
            (set, None),
            (set, Some("darken")),
            (set, Some("darkenLess")),
            (set, Some("lighten")),
            (set, Some("lightenLess")),
            (set, Some("none")),
        ]
    );
    // So are those of a free path.
    let document = read_fixture(Fixture {
        body: r##"<text:p><draw:path svg:width="10pt" svg:height="10pt" svg:viewBox="0 0 10 10" svg:d="M0 0H10V10H0ZM2 2H8V8H2Z"/>x</text:p>"##,
        ..Fixture::default()
    });
    let shape = only_shape(&document);
    assert_eq!(shape.subpaths.len(), 1);
    assert_eq!(shape.subpath_paint[0].fill_rule.as_deref(), set);
}

#[test]
fn ellipse_segments_run_clockwise() {
    // From 3 o'clock over 6 o'clock to 9 o'clock.
    assert_eq!(
        custom_shape_points(
            r##"<draw:enhanced-geometry svg:viewBox="0 0 100 100" draw:enhanced-path="U 50 50 50 50 0 180 N"/>"##
        ),
        [[(1.0, 0.5), (0.5, 1.0), (0.0, 0.5)]]
    );
}
