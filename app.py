"""Interactive DFM -> XLSForm/XForm workflow. Run: streamlit run app.py"""
import hashlib
import json
import re
from dataclasses import asdict
from pathlib import Path

class DemoFile:
    """UploadedFile-compatible in-memory example (no network required)."""
    def __init__(self, path):
        self.path = Path(path)
        self.name = self.path.name
    def getvalue(self):
        return self.path.read_bytes()


import streamlit as st
from dfm_core import (Question, load_questions, sheet_options, scan_questions,
                      validate_answer, validate_ai_proposal, calculation_preview, construct_workbook,
                      compile_xform, norm, map_type, codes_for_question, validate_display, display_source_candidates)
from local_ai import propose_rule, ollama_status
from hosted_ai import hosted_config, propose_rule_hosted, ModelServiceError

st.set_page_config(page_title='DFM Clarify AI | Browser + Local AI',page_icon='🧩',layout='wide')
st.markdown('''<style>
.block-container{padding-top:1.3rem;max-width:1160px}
.subtle{font-size:.85rem;color:#6c7882}
.splash{background:linear-gradient(110deg,#124c3d,#237f73);color:white;border-radius:14px;padding:1.25rem 1.6rem}
.splash h1{margin:0;font-size:1.9rem}
.splash p{margin:6px 0 0 0;color:#e2f0ed}
[data-testid="stChatMessage"]{border:1px solid #dce5e3;border-radius:11px}
</style><div class="splash"><h1>DFM Clarify AI</h1>
<p>Interpret Excel rules → clarify ambiguous references → generate reviewed CommCare XML</p></div>''',unsafe_allow_html=True)
st.caption('AI Week prototype | Built-in interpretation + optional hosted/local AI | Every uncertain rule is reviewed before XML')

with st.sidebar:
    st.markdown('### 1. Try a sample or upload')
    source_choice=st.radio('Choose your source', ['Try a demo questionnaire', 'Upload an Excel DFM'], index=0)
    if source_choice == 'Try a demo questionnaire':
        demo_files={
            '01 · Easy household survey': 'DFM_01_Easy_Household_Survey.xlsx',
            '02 · Medium PDM survey': 'DFM_02_Medium_PDM_Survey.xlsx',
            '03 · Advanced clarification challenge': 'DFM_03_Advanced_Clarification_Test.xlsx',
            '04 · Live AI language challenge': 'DFM_04_Language_Model_Challenge.xlsx',
        }
        selected_demo=st.selectbox('Demo difficulty', list(demo_files), index=1)
        demo_path=Path(__file__).resolve().parent / 'examples' / demo_files[selected_demo]
        if not demo_path.is_file():
            st.error(f'Demo workbook not found: {demo_path.name}')
            st.stop()
        file=DemoFile(demo_path)
        st.download_button('Download this demo workbook', demo_path.read_bytes(),
                           file_name=demo_path.name,
                           mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
                           use_container_width=True)
    else:
        allowed_upload=st.checkbox('I confirm this file contains only synthetic data or material approved for this hosting environment.', value=False)
        if allowed_upload:
            file=st.file_uploader('Excel DFM template',type=['xlsx'],
                                  help='A DFM design worksheet, not an XLSForm. Do not upload confidential WHH data to an unapproved service.')
        else:
            file=None
            st.caption('Confirm the data handling statement to enable upload.')
    st.warning('Public demo: do not upload confidential WHH questionnaires, personal data, or participant records. For operational documents, use the local installation or approved infrastructure.')
    st.markdown('### 2. Language understanding')
    st.info('Case-insensitive rule interpretation is always available. A language model can assist with complex wording, but never publishes unverified logic.')
    try:
        hosted=hosted_config(st.secrets.get('hosted_ai', {}))
    except (FileNotFoundError, KeyError):
        hosted=None
    except ValueError as exc:
        hosted=None
        st.error('Hosted AI configuration error: '+str(exc))
    engines=['Built-in interpretation']
    if hosted:
        engines.append('Hosted AI (external provider)')
    engines.append('Local Ollama (same computer)')
    default_engine=1 if hosted else 0
    ai_engine=st.radio('Choose interpretation engine', engines, index=default_engine)
    ai_ready=False
    model_name='qwen2.5:3b'
    if ai_engine=='Hosted AI (external provider)':
        ai_ready=True  # Configured, not yet tested by a live API request
        model_name=hosted['model']
        st.caption(f'Hosted AI configured: {model_name}. Connection is verified on the first AI request.')
        st.warning('Hosted AI sends only the selected instruction and nearby question descriptions to the configured external provider. Use synthetic or explicitly approved files only.')
    elif ai_engine=='Local Ollama (same computer)':
        model_name=st.text_input('Ollama model',value='qwen2.5:3b')
        ai_ready,ai_status=ollama_status(model_name)
        if ai_ready:
            st.success('Ollama available on this computer: '+model_name)
        else:
            st.info('Ollama not available here. Built-in interpretation remains usable. '+ai_status)
    else:
        st.caption('No external AI call: common-language rules and interactive clarifications remain available.')
    use_ai=ai_engine!='Built-in interpretation'

    def ask_model(issue, qs, user_message=''):
        if ai_engine=='Hosted AI (external provider)' and hosted:
            answer=propose_rule_hosted(issue, qs, hosted, user_message=user_message)
        elif ai_engine=='Local Ollama (same computer)' and ai_ready:
            answer=propose_rule(issue, qs, model=model_name, user_message=user_message)
        else:
            raise ModelServiceError('No language model is connected. Use built-in interpretation or configure a model.')
        st.session_state.model_requests=st.session_state.get('model_requests',0)+1
        return answer

    st.markdown('### 3. Conversion safety')
    st.info('Clear conditions are converted by rules. Unclear references, missing IDs/types, prose calculations and unsupported fields must be discussed in chat before XML generation.')

if file is None:
    st.markdown('### How it works')
    st.markdown('**Upload an Excel DFM → select the design sheet → review clear interpretations → resolve ambiguities in chat → download a validated draft XLSForm and compiled XML.**')
    st.markdown('Examples:')
    st.code("Only displayed if the response to A3a is 'yes'",language='text')
    st.code('Insert a formula that adds up all numbers of male household members',language='text')
    st.markdown('If `A4` is repeated or a reference points to an empty/header row, the assistant asks which actual question was intended.')
    st.stop()

source=file.getvalue()
try:
    options=sheet_options(source)
except Exception as e:
    st.error(f'Could not open Excel workbook: {e}')
    st.stop()
options=[x for x in options if x.lower()!='form_template_fr'] or options
if not options:
    st.error('No DFM form-design sheet found.')
    st.stop()
sheet=st.selectbox('Which form-design worksheet should be converted?',options,index=len(options)-1)
try:
    qs=load_questions(source,sheet)
    auto,issues=scan_questions(qs)
except Exception as e:
    st.error(f'This sheet cannot be interpreted: {e}')
    st.stop()

identity=hashlib.sha256(source+sheet.encode()).hexdigest()
if st.session_state.get('active_source')!=identity:
    st.session_state.active_source=identity
    st.session_state.resolved={}
    st.session_state.history=[]
    st.session_state.ai_proposals={}
    st.session_state.active_issue=None
    st.session_state.generated=None
    st.session_state.chat_warning=None
    st.session_state.model_requests=0

# Large questionnaires may need several sessions: allow verified audit restoration.
with st.sidebar:
    previous=st.file_uploader('Resume earlier clarifications (saved audit JSON)',type=['json'],key='audit_restore')
    if previous is not None:
        try:
            imported=json.loads(previous.getvalue().decode('utf-8'))
            restore_id=hashlib.sha256(previous.getvalue()).hexdigest()
            if st.session_state.get('restored_audit')!=restore_id:
                if (imported.get('source_sha256')!=hashlib.sha256(source).hexdigest()
                        or imported.get('sheet')!=sheet):
                    st.error('This audit does not match the currently uploaded workbook and selected sheet.')
                else:
                    keys={x.key for x in issues}
                    candidate=imported.get('answers',{})
                    if not isinstance(candidate,dict) or any(not isinstance(v,dict) for v in candidate.values()):
                        st.error('Audit has invalid clarification values.')
                    else:
                        # New language rules may resolve old clarification issues automatically.
                        # Keep the original file SHA/sheet identity check; ignore obsolete keys.
                        restored={k:v for k,v in candidate.items() if k in keys}
                        obsolete=len(candidate)-len(restored)
                        st.session_state.resolved=restored
                        st.session_state.generated=None
                        st.session_state.restored_audit=restore_id
                        st.success(f'Restored {len(restored)} clarification answers. {obsolete} old item(s) now handled automatically or no longer applicable.')
                        st.rerun()
        except Exception as exc:
            st.error(f'Cannot restore audit: {exc}')
resolved=st.session_state.resolved
unresolved=[i for i in issues if i.key not in resolved]
left,middle,right=st.columns(3)
left.metric('Questions / sections',len(qs))
middle.metric('Rules interpreted automatically',len(auto))
right.metric('Clarifications remaining',len(unresolved))
if issues:
    st.progress((len(issues)-len(unresolved))/len(issues),text=f'{len(issues)-len(unresolved)} of {len(issues)} clarifications answered')

with st.expander('View source parsing and automatically interpreted instructions',expanded=False):
    st.caption('All row numbers refer to the original Excel worksheet, not the 1-based index in a filtered table.')
    st.dataframe([{'Excel row':q.row,'ID':q.sid,'Question ID':q.qid,'Type':q.qtype,'Question':q.label[:95],
                   'Display text':q.display[:100],'Constraint text':q.constraint[:100], 'Calculation text':q.calculation[:100]} for q in qs],
                 use_container_width=True,hide_index=True,height=300)
    st.dataframe([{'Source row / field':key,'Verified rule':json.dumps(rule)} for key,rule in auto.items()],
                 use_container_width=True,hide_index=True,height=260)

st.markdown('### Clarify before conversion')
st.caption('The demo samples are synthetic; a proposed interpretation is not a verified questionnaire decision.')
chat_col,side_col=st.columns([1.8,1],gap='large')

with chat_col:
    if unresolved:
        options={f"Row {i.row} · {i.field} · {i.source[:65]}":i.key for i in unresolved}
        keys=list(options.values());labels=list(options.keys())
        active=st.session_state.get('active_issue')
        if active not in keys:
            active=keys[0]
        index=keys.index(active)
        selection=st.selectbox('Question to clarify',labels,index=index,key='issue_picker')
        issue=next(i for i in unresolved if i.key==options[selection])
        st.session_state.active_issue=issue.key
        target=next(q for q in qs if q.row==issue.row)
        with st.chat_message('assistant'):
            st.markdown(f'**Excel row {issue.row} · {issue.field.replace("_"," ").title()}**')
            st.write(f'**Question:** {target.label[:450] or "(No question label)"}')
            st.markdown('**Original instruction:**')
            st.code(issue.source or '(blank)',language='text')
            st.warning(issue.reason)
            if issue.suggested:
                st.markdown('**Proposed interpretation — review the source fields:**')
                if issue.field == 'calculation':
                    matches = calculation_preview(issue.suggested, qs)
                    if matches:
                        st.dataframe(matches, use_container_width=True, hide_index=True)
                        st.caption('Proposed sum: ' + ' + '.join(x['Source ID'] for x in matches)
                                   + '. Please confirm that every relevant age group is included.')
                    else:
                        st.warning('Candidate field list could not be verified. Please clarify.')
                elif issue.field=='display':
                    row_name=issue.suggested.get('ref','')
                    display_value=issue.suggested.get('value','')
                    st.info(f'Suggested condition: use **{row_name}** when its answer contains **{display_value}**. This is a proposal, not an accepted correction.')
                elif issue.field=='qid':
                    st.info(f'Suggested question ID: **{issue.suggested.get("value", "")}** (from the designer comment).')
                elif issue.field=='choices':
                    st.info('Suggested answer choices from the designer comment:')
                    st.write(' | '.join(issue.suggested.get('value','').splitlines()))
                else:
                    st.json(issue.suggested, expanded=False)
            elif issue.field=='display':
                st.info('The reference cannot be validated as written. Identify the intended question, e.g. `C3 = No` or `row 7 = Beneficiary households`.')
            elif issue.field=='calculation':
                st.info('Explain the calculation in everyday language. If I can identify the source questions, I will show them for confirmation. Otherwise, use the selected language model or specify question IDs.')
            elif issue.field=='qid':
                st.info('Reply with a unique Question ID, e.g. `household_kebele_alt`, or `omit row` if it must not be included.')
            elif issue.field=='qtype':
                st.info('Reply with the correct type, e.g. `text`, `integer`, `select_one`, `select_multiple`, `geopoint` or `note`.')
            elif issue.field=='choices':
                st.info('Reply with the answer options separated by semicolons, e.g. `Yes; No; Other`.')
            elif issue.field=='constraint':
                st.info('Explain the limit naturally (for example, `Only numbers from zero to one hundred`). The parser recognizes common limits and written-out numbers; unusual restrictions may need the language model or clarification.')
        if issue.field=='display':
            with st.expander('Choose the intended earlier question (no coding needed)',expanded=not bool(issue.suggested)):
                candidates=display_source_candidates(qs,issue.row,issue.source)
                if candidates:
                    st.caption('Only questions BEFORE this row that can accept the requested answer are shown. '
                               'The order is a suggestion, NOT a confirmed meaning.')
                    by_row={entry['row']:entry for entry in candidates}
                    picked=st.selectbox('Which existing question did the designer mean?',
                        options=[entry['row'] for entry in candidates],
                        format_func=lambda r:f"Excel row {r} | {by_row[r]['sid'] or by_row[r]['qid']} | {by_row[r]['label'][:88]}",
                        key=f'display_question_{issue.key}')
                    selected=by_row[picked]
                    st.caption(selected['reason'])
                    chosen=next(q for q in qs if q.row==picked)
                    response_value=selected['expected']
                    if selected['matching_choices']:
                        choices=selected['matching_choices']
                        response_value=st.selectbox('Trigger when the answer is',
                            options=[label for label,code in choices],
                            key=f'display_value_{issue.key}_{picked}')
                    else:
                        response_value=st.text_input('Trigger when this value is entered',
                            value=response_value,key=f'display_value_{issue.key}_{picked}')
                    st.info(f"Proposed rule: show **{target.label[:75]}** only if **{chosen.label[:75]}** = **{response_value}**. "
                            "Please confirm that this is what the survey designer intended.")
                    if st.button('Confirm this question and answer',key=f'display_apply_{issue.key}',
                                 disabled=not bool(response_value)):
                        proposal={'op':'equals','ref':f'row {chosen.row}','value':response_value}
                        result,reason=validate_display(proposal,qs,target_row=issue.row)
                        if result:
                            resolved[issue.key]=result
                            st.session_state.history.append({'role':'assistant','text':
                                f'Confirmed display condition for row {issue.row}: earlier Excel row {chosen.row}, answer {response_value!r}.'})
                            st.session_state.chat_warning=None
                            st.session_state.active_issue=None
                            st.session_state.generated=None
                        else:st.session_state.chat_warning=reason
                        st.rerun()
                else:
                    st.warning('No earlier response-bearing question has a compatible value. '
                               'This may be an invalid source instruction; correct the original DFM or clarify in chat. '
                               'The tool will not select a later question or a heading.')
        elif issue.candidates and not issue.suggested and issue.field=='calculation':
            with st.expander('Source questions nearby (for reference)',expanded=False):
                st.dataframe(issue.candidates,hide_index=True,use_container_width=True)
        for entry in st.session_state.history[-6:]:
            with st.chat_message(entry['role']):
                st.markdown(entry['text'])
        if st.session_state.get('chat_warning'):
            st.error(st.session_state.chat_warning)
        response=st.chat_input('Your clarification (or type "omit instruction")')
        if response:
            st.session_state.history.append({'role':'user','text':response})
            if norm(response) in ('confirm','accept','yes') and issue.key in st.session_state.ai_proposals:
                result,reason=st.session_state.ai_proposals[issue.key],''
            else:
                result,reason=validate_answer(issue,response,qs,resolved)
                if (not result and use_ai and ai_ready and issue.field in ('calculation','display','constraint')
                        and not (issue.suggested and norm(response)==norm(issue.source))):
                    # Local interpretation is a PROPOSAL, never an automatic rule.
                    # The user must confirm it in the next interaction.
                    try:
                        with st.spinner('Interpreting your explanation with the selected model...'):
                            proposal=ask_model(issue,qs,user_message=response)
                            proposed,ai_reason=validate_ai_proposal(issue,proposal,qs)
                        if proposed:
                            st.session_state.ai_proposals[issue.key]=proposed
                            reason='AI drafted a possible interpretation. Review it and confirm before conversion.'
                            st.session_state.history.append({'role':'assistant','text':
                                f'Proposed rule (not yet accepted): `{json.dumps(proposed)}`. ' + reason})
                        else:
                            reason=f'Clarification still needed: {ai_reason}'
                    except Exception as e:
                        reason=f'{reason} Local model unavailable: {e}'
            if result:
                st.session_state.resolved[issue.key]=result
                st.session_state.history.append({'role':'assistant','text':f'Accepted for row {issue.row}, {issue.field}: `{json.dumps(result)}`'})
                st.session_state.chat_warning=None
                st.session_state.active_issue=None
                st.session_state.generated=None
            else:
                st.session_state.chat_warning=reason
            st.rerun()
        control_a,control_b=st.columns(2)
        with control_a:
            if issue.suggested and st.button('Confirm proposed interpretation',use_container_width=True):
                result,reason=validate_answer(issue,'confirm',qs,resolved)
                if result:
                    resolved[issue.key]=result;st.session_state.chat_warning=None;st.session_state.active_issue=None
                    st.session_state.generated=None
                    st.session_state.history.append({'role':'assistant','text':f'Confirmed source-based proposal for Excel row {issue.row}. The audit records the decision.'})
                else:st.session_state.chat_warning=reason
                st.rerun()
        with control_b:
            if use_ai and issue.field in ('display','constraint','calculation'):
                if st.button('Ask AI to interpret this instruction',use_container_width=True,disabled=not ai_ready):
                    try:
                        with st.spinner('Requesting a draft interpretation...'):
                            proposal=ask_model(issue,qs)
                            valid,reason=validate_ai_proposal(issue,proposal,qs)
                        if valid:
                            st.session_state.ai_proposals[issue.key]=valid
                            st.session_state.history.append({'role':'assistant','text':
                                f'AI proposed a rule for Excel row {issue.row}. Review the interpretation below, then confirm or correct it.'})
                            st.session_state.chat_warning=None
                        else:
                            st.session_state.history.append({'role':'assistant','text':
                                f'The selected AI could not safely resolve row {issue.row}: {reason}. Please clarify the reference or exact formula.'})
                        st.rerun()
                    except Exception as e:
                        st.error(f'The selected language model could not complete this interpretation: {e}. You can still clarify manually.')
        if use_ai and not ai_ready and issue.field in ('display','constraint','calculation') and not issue.suggested:
            st.caption('No language model is available. Use guided clarification or configure an approved model in the sidebar.')
        if issue.key in st.session_state.ai_proposals:
            proposal=st.session_state.ai_proposals[issue.key]
            if issue.field=='calculation':
                parts=calculation_preview(proposal,qs)
                if parts:
                    st.markdown('**AI proposal — add these source fields:**')
                    st.dataframe(parts,hide_index=True,use_container_width=True)
                else:
                    st.warning('Unable to preview the calculation; do not confirm without checking the source.')
            elif issue.field=='display':
                ref=next((q for q in qs if q.row==proposal.get('ref_row')),None)
                st.info('AI proposal: show this question when **'+(ref.label if ref else str(proposal.get('ref_qid')))+
                        '** has answer **'+str(proposal.get('value'))+'**.')
            elif issue.field=='constraint':
                if proposal.get('op')=='between':
                    st.info('AI proposal: accept numbers from **'+str(proposal['lower'])+'** through **'+str(proposal['upper'])+'**, inclusive.')
                elif proposal.get('op')=='compare':
                    st.info('AI proposal: allow values where answer **'+proposal['sign']+' '+str(proposal['value'])+'**.')
                else:st.info('AI proposal: date must be on or before today.')
            with st.expander('Verified internal rule (technical details)'):
                st.json(proposal)
            if st.button('Confirm AI interpretation',type='primary',key=f'ai_confirm_{issue.key}',use_container_width=True):
                st.session_state.resolved[issue.key]=proposal
                st.session_state.ai_proposals.pop(issue.key,None)
                st.session_state.history.append({'role':'assistant','text':f'Human-confirmed model proposal for Excel row {issue.row}.'})
                st.session_state.active_issue=None
                st.session_state.generated=None
                st.session_state.chat_warning=None
                st.rerun()

        st.caption('You may explicitly type `omit instruction` to leave a nonessential rule out. That decision is recorded. For an invalid entire row use `omit row`. Do not omit important logic without reviewing consequences.')
    else:
        st.success('All detected ambiguities have been addressed. The draft form can now be compiled.')

with side_col:
    st.markdown('**Outstanding clarification categories**')
    from collections import Counter
    counts=Counter(x.field for x in unresolved)
    for name,count in counts.most_common():
        st.write(f'• {name.replace("_"," ").title()}: {count}')
    st.divider()
    st.markdown('**Recently accepted answers**')
    if resolved:
        for key,v in list(resolved.items())[-12:]:
            st.caption(f'{key} → {json.dumps(v,ensure_ascii=False)[:100]}')
    else:
        st.caption('Nothing accepted yet.')
    st.caption(f'Completed language-model requests this session: {st.session_state.get("model_requests", 0)}')
    audit={
        'source_filename':file.name,'source_sha256':hashlib.sha256(source).hexdigest(),'sheet':sheet,'question_rows':len(qs),'automatic_rules':auto,
        'clarifications':[asdict(i) for i in issues], 'answers':resolved,
        'unresolved':[asdict(i) for i in unresolved],
        'engine_mode': ai_engine, 'model_requests_this_session': st.session_state.get('model_requests',0),'notice':'Every omitted rule must be explicitly recorded. XML is not validated inside CommCare.'
    }
    st.download_button('Download interpretation audit (JSON)',data=json.dumps(audit,indent=2,ensure_ascii=False),
        file_name='dfm_interpretation_audit.json',mime='application/json',use_container_width=True)
    if st.button('Reset answers for this file',use_container_width=True):
        st.session_state.resolved={};st.session_state.history=[];st.session_state.ai_proposals={}
        st.session_state.active_issue=None;st.session_state.generated=None;st.session_state.chat_warning=None
        st.rerun()

st.divider()
st.markdown('### Generate the reviewed form')
form_title=st.text_input('Form title',value=re.sub(r'[_\-]+',' ',file.name.rsplit('.',1)[0])[:70])
if unresolved:
    st.warning(f'Conversion is blocked until {len(unresolved)} ambiguous or structurally incomplete item(s) are addressed in the chat. No rule will be silently guessed.')
else:
    if st.button('Compile XLSForm and XForm XML',type='primary',use_container_width=True):
        try:
            xlsx=construct_workbook(qs,auto,resolved,form_title)
            output={'xlsx':xlsx,'xml':None,'error':None}
            try:
                output['xml']=compile_xform(xlsx)
            except ImportError:
                output['error']='pyxform is not installed; install requirements.txt to compile XML.'
            except Exception as e:
                output['error']=f'Form compilation/compatibility check failed: {e}. Resolve unsupported dynamic choices or revise the source before importing to CommCare.'
            st.session_state.generated=output
        except Exception as e:
            st.error(f'Conversion blocked: {e}')
    if st.session_state.get('generated'):
        obj=st.session_state.generated
        st.download_button('Download normalized XLSForm (.xlsx)',obj['xlsx'],file_name='reviewed_dfm.xlsform.xlsx',
                           mime='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')
        if obj['xml']:
            st.success('XML generated with ordinary fixed-choice lists (no lookup-table itemsets). Final CommCare HQ import/testing is still required.')
            st.download_button('Download CommCare XForm (.xml)',obj['xml'],file_name='reviewed_dfm.xml',mime='application/xml')
        else:
            st.error(obj['error'])
st.caption('Import the generated XML into a NEW blank CommCare form: Form Settings → Actions → Upload. Validate display logic, repeat groups, calculations, languages and end-to-end submissions in your own domain before using it with participants.')
