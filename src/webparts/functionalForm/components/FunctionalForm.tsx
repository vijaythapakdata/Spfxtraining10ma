import * as React from 'react';
// import styles from './FunctionalForm.module.scss';
import type { IFunctionalFormProps } from './IFunctionalFormProps';
import type { IFunctionalFormState } from './IFunctionalFormState';
import {Web} from "@pnp/sp/presets/all";
import {Dialog} from "@microsoft/sp-dialog";
import { TextField,PrimaryButton } from '@fluentui/react';
const  FunctionalForm:React.FC<IFunctionalFormProps>=(props)=>{
  const [formdata,setFormData]=React.useState<IFunctionalFormState>({
    Name:'',
    Email:'',
    Age:''
  });
  //function to handle form submission
const createForm=async()=>{
  const web=Web(props.siteurl);
  const lists=web.lists.getByTitle(props.ListName);
  const items=await lists.items.add({
    Title:formdata.Name,
    EmailAddress:formdata.Email,
    Age:parseInt(formdata.Age)
  });
Dialog.alert(`Item created with id: ${items.data.Id}`);
console.log(items);
//reset form data
setFormData({
  Name:"",
  Email:"",
  Age:""
});
}
//event handle for input change
const handleChange=(fieldValue:keyof IFunctionalFormState,value:string|number)=>{
  setFormData(prev=>({...prev,[fieldValue]:value}));
}
  return(
    <>
    <TextField
    label='Name' value={formdata.Name}
    onChange={(_,newName)=>handleChange('Name',newName||'')}
    />
       <TextField
    label='Email Address' value={formdata.Email}
    onChange={(_,newEmail)=>handleChange('Email',newEmail||'')}
    />
       <TextField
    label='Age' value={formdata.Age}
    onChange={(_,newAge)=>handleChange('Age',newAge||'')}
    />
    <br/>
    <PrimaryButton text="Save" onClick={createForm} iconProps={{iconName:'save'}}/>
    </>
  )
}
export default  FunctionalForm;
